Attribute VB_Name = "modJobsDashboard"
'==============================================================================
' Data Jobs & Salary Analytics Dashboard  -  v2.1
' Platform : Excel for Windows 2016 / 2019 / 2021 / 365 (not Mac, not Excel Online)
' Entry    : BuildJobsDashboard  (the only Public procedure)
' Source   : "Sheet1" (never modified; header row = first row of the data)
' Output   : Dashboard, Pivot, CleanData (tblJobs), SkillsData (tblSkills)
'
' DESIGN NOTE - why every PivotTable uses tblSkills
'   Slicers cannot be shared between PivotTables built on different PivotCaches.
'   tblSkills therefore holds ONE ROW PER JOB-SKILL, plus a flag column (JobFlag)
'   that is 1 on the first row of each job and 0 on the others. Salary and remote
'   values are written only on that first row. So:
'     Job postings   = SUM(JobFlag)         (never double counts a job)
'     Average salary = AVERAGE(salary col)  (blank cells ignored, one value per job)
'     Skill mentions = SUM(HasSkill)
'   Jobs with no skills keep one row with skill "(No skills listed)", HasSkill = 0.
'   Result: ONE set of slicers drives every KPI, chart and PivotTable.
'
' Status   : NOT executed by the author (no Excel available). Test before sharing.
'==============================================================================
Option Explicit

Private Const SRC_SHEET As String = "Sheet1"
Private Const WS_CLEAN As String = "CleanData"
Private Const WS_SKILLS As String = "SkillsData"
Private Const WS_PIVOT As String = "Pivot"
Private Const WS_DASH As String = "Dashboard"
Private Const TBL_JOBS As String = "tblJobs"
Private Const TBL_SKILLS As String = "tblSkills"
Private Const NSRC As Long = 16           ' columns in the source data
Private Const NCLEAN As Long = 21         ' JobID + 16 source + Month, RemoteType, IsRemote, EmploymentGroup
Private Const NSK As Long = 16            ' columns in tblSkills
Private Const MAX_ROWS As Long = 1048575
Private Const NOT_SPEC As String = "Not Specified"
Private Const NO_SKILL As String = "(No skills listed)"
Private Const EMP_TOP As Long = 5         ' employment types kept separate in the donut

Private mLog As String
Private mWhere As String                 ' finer-grained location, shown in error messages
Private mPivots As Collection             ' every PivotTable, keyed by name

'------------------------------------------------------------------------------
' PUBLIC ENTRY POINT
'------------------------------------------------------------------------------
Public Sub BuildJobsDashboard()
    Dim wb As Workbook
    Dim wsSrc As Worksheet, wsDash As Worksheet
    Dim loJobs As ListObject, loSkills As ListObject
    Dim srcCols(1 To NSRC) As Long
    Dim calcMode As XlCalculation
    Dim stepName As String, errMsg As String

    Set wb = ThisWorkbook
    calcMode = Application.Calculation
    On Error GoTo EH

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual

    Set mPivots = New Collection
    mLog = vbNullString
    mWhere = vbNullString

    stepName = "validating Sheet1":              Application.StatusBar = "Dashboard: " & stepName
    Set wsSrc = ValidateSource(wb, srcCols)

    stepName = "removing previous output":       Application.StatusBar = "Dashboard: " & stepName
    RemoveOldOutput wb

    stepName = "preparing CleanData / tblJobs":  Application.StatusBar = "Dashboard: " & stepName
    Set loJobs = PrepareCleanData(wsSrc, srcCols)

    stepName = "building SkillsData / tblSkills": Application.StatusBar = "Dashboard: " & stepName
    Set loSkills = BuildSkillsData(loJobs)

    stepName = "building PivotTables":           Application.StatusBar = "Dashboard: " & stepName
    BuildPivotSheet wb, loSkills

    stepName = "building the Dashboard":         Application.StatusBar = "Dashboard: " & stepName
    Set wsDash = BuildDashboardSheet(wb)

    stepName = "refreshing":                     Application.StatusBar = "Dashboard: " & stepName
    RefreshEverything wb

    stepName = "finishing"
    wsDash.Activate
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.Zoom = 80

    MsgBox "Dashboard built successfully." & vbCrLf & vbCrLf & mLog & vbCrLf & _
           "Save the workbook as .xlsm to keep the macro.", vbInformation, "Data Jobs Dashboard"

Cleanup:
    Application.Calculation = calcMode
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.StatusBar = False
    If Len(errMsg) > 0 Then MsgBox errMsg, vbCritical, "Dashboard build failed"
    Exit Sub

EH:
    errMsg = "Error while " & stepName & ":" & vbCrLf & vbCrLf & _
             Err.Description & vbCrLf & "(Error " & Err.Number & ")" & vbCrLf & _
             "Location: " & mWhere
    Resume Cleanup
End Sub

'------------------------------------------------------------------------------
' DATA PREPARATION
'------------------------------------------------------------------------------
Private Function SrcHeaders() As Variant
    SrcHeaders = Array("job_title_short", "job_title", "job_location", "job_via", _
        "job_schedule_type", "job_work_from_home", "search_location", "job_posted_date", _
        "job_no_degree_mention", "job_health_insurance", "job_country", "salary_rate", _
        "salary_year_avg", "salary_hour_avg", "company_name", "job_skills")
End Function

' Confirms Sheet1 exists and maps each required header to its column position.
Private Function ValidateSource(wb As Workbook, srcCols() As Long) As Worksheet
    Dim ws As Worksheet, ur As Range, hdr As Variant, names As Variant
    Dim i As Long, c As Long, missing As String

    If Not SheetExists(wb, SRC_SHEET) Then
        Err.Raise vbObjectError + 1001, "ValidateSource", "Worksheet '" & SRC_SHEET & "' was not found."
    End If
    Set ws = wb.Worksheets(SRC_SHEET)
    Set ur = ws.UsedRange
    If ur.Rows.Count < 2 Then Err.Raise vbObjectError + 1002, "ValidateSource", "'" & SRC_SHEET & "' has no data rows."
    If ur.Columns.Count < NSRC Then Err.Raise vbObjectError + 1003, "ValidateSource", _
        "'" & SRC_SHEET & "' has only " & ur.Columns.Count & " columns; " & NSRC & " are expected."

    names = SrcHeaders()
    hdr = ur.Rows(1).Value
    For i = 1 To NSRC
        srcCols(i) = 0
        For c = 1 To UBound(hdr, 2)
            If Not IsError(hdr(1, c)) Then
                If LCase$(Trim$(CStr(hdr(1, c)))) = LCase$(names(i - 1)) Then srcCols(i) = c: Exit For
            End If
        Next c
        If srcCols(i) = 0 Then missing = missing & vbLf & "  - " & names(i - 1)
    Next i
    If Len(missing) > 0 Then
        Err.Raise vbObjectError + 1004, "ValidateSource", _
            "Required column header(s) not found in the first row of " & SRC_SHEET & ":" & missing
    End If
    Set ValidateSource = ws
End Function

Private Sub RemoveOldOutput(wb As Workbook)
    Dim nm As Variant, i As Long, sn As String
    For Each nm In Array(WS_DASH, WS_PIVOT, WS_CLEAN, WS_SKILLS)
        If SheetExists(wb, CStr(nm)) Then wb.Worksheets(CStr(nm)).Delete
    Next nm
    For i = wb.SlicerCaches.Count To 1 Step -1
        sn = wb.SlicerCaches(i).Name
        If InStr(sn, "scJ_") > 0 Then wb.SlicerCaches(i).Delete
    Next i
End Sub

' Reads Sheet1 into memory, drops blank rows and exact duplicates, normalises types
' and writes the result to CleanData as table tblJobs. Sheet1 is never modified.
Private Function PrepareCleanData(wsSrc As Worksheet, srcCols() As Long) As ListObject
    Dim v As Variant, out() As Variant, f(1 To NSRC) As Variant
    Dim nR As Long, r As Long, c As Long, n As Long, i As Long
    Dim dict As Object, key As String, anyData As Boolean, grp As Object
    Dim nBlank As Long, nDup As Long, nNoDate As Long, nOutPeriod As Long, nNoSal As Long
    Dim d As Variant, wfh As String
    Dim ws As Worksheet, lo As ListObject, hdr As Variant

    v = wsSrc.UsedRange.Value
    nR = UBound(v, 1)
    ReDim out(1 To nR - 1, 1 To NCLEAN)
    Set dict = CreateObject("Scripting.Dictionary")

    For r = 2 To nR
        anyData = False
        key = vbNullString
        For c = 1 To NSRC
            f(c) = v(r, srcCols(c))
            If IsError(f(c)) Then f(c) = Empty
            If VarType(f(c)) = vbString Then
                If Len(Trim$(CStr(f(c)))) = 0 Then f(c) = Empty
            End If
            If Not IsEmpty(f(c)) Then anyData = True: key = key & CStr(f(c))
            key = key & Chr$(30)
        Next c

        If Not anyData Then
            nBlank = nBlank + 1
        ElseIf dict.Exists(key) Then
            nDup = nDup + 1                                ' exact duplicate of an earlier row
        Else
            dict.Add key, 0
            n = n + 1
            out(n, 1) = n                                  ' JobID
            out(n, 2) = TextOrDefault(f(1))                ' job_title_short
            out(n, 3) = f(2)                               ' job_title
            out(n, 4) = f(3)                               ' job_location
            out(n, 5) = TextOrDefault(f(4))                ' job_via
            out(n, 6) = TextOrDefault(f(5))                ' job_schedule_type
            wfh = WfhText(f(6))
            out(n, 7) = wfh                                ' job_work_from_home -> "TRUE"/"FALSE"
            out(n, 8) = f(7)                               ' search_location
            d = ParseDate(f(8))
            out(n, 9) = d                                  ' job_posted_date (real date)
            If IsEmpty(d) Then
                nNoDate = nNoDate + 1
                out(n, 18) = "Unknown"
            Else
                out(n, 18) = Format$(d, "mm-mmm")          ' Month, e.g. 01-Jan (sorts correctly)
                If Year(d) <> 2023 Then nOutPeriod = nOutPeriod + 1
            End If
            out(n, 10) = f(9)                              ' job_no_degree_mention
            out(n, 11) = f(10)                             ' job_health_insurance
            out(n, 12) = TextOrDefault(f(11))              ' job_country
            out(n, 13) = f(12)                             ' salary_rate
            out(n, 14) = ToNumber(f(13))                   ' salary_year_avg (blank stays blank)
            out(n, 15) = ToNumber(f(14))                   ' salary_hour_avg (blank stays blank)
            If IsEmpty(out(n, 14)) And IsEmpty(out(n, 15)) Then nNoSal = nNoSal + 1
            out(n, 16) = TextOrDefault(f(15))              ' company_name
            out(n, 17) = f(16)                             ' job_skills
            Select Case wfh
                Case "TRUE":  out(n, 19) = "Remote":     out(n, 20) = 1
                Case "FALSE": out(n, 19) = "Non-Remote": out(n, 20) = 0
                Case Else:    out(n, 19) = NOT_SPEC:     out(n, 20) = 0
            End Select
        End If
    Next r

    If n = 0 Then Err.Raise vbObjectError + 1010, "PrepareCleanData", "No usable data rows were found in " & SRC_SHEET & "."

    ' EmploymentGroup: the EMP_TOP most common schedule types stay as they are, the rest
    ' become "Other Types" (keeps the employment donut readable; job_schedule_type is untouched).
    Set grp = EmpGroupMap(out, n)
    For i = 1 To n
        If grp.Exists(out(i, 6)) Then out(i, 21) = out(i, 6) Else out(i, 21) = "Other Types"
    Next i

    Set ws = wsSrc.Parent.Worksheets.Add(After:=wsSrc.Parent.Worksheets(wsSrc.Parent.Worksheets.Count))
    ws.Name = WS_CLEAN
    ws.Range("B:H,L:M,P:S,U:U").NumberFormat = "@"       ' text first, so "01-Jan" is not turned into a date
    hdr = Array("JobID", "job_title_short", "job_title", "job_location", "job_via", _
        "job_schedule_type", "job_work_from_home", "search_location", "job_posted_date", _
        "job_no_degree_mention", "job_health_insurance", "job_country", "salary_rate", _
        "salary_year_avg", "salary_hour_avg", "company_name", "job_skills", _
        "Month", "RemoteType", "IsRemote", "EmploymentGroup")
    For i = 0 To NCLEAN - 1
        ws.Cells(1, i + 1).Value = hdr(i)
    Next i
    ws.Range("A2").Resize(n, NCLEAN).Value = out         ' extra array rows beyond n are ignored
    Erase out

    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1").Resize(n + 1, NCLEAN), , xlYes)
    lo.Name = TBL_JOBS
    lo.TableStyle = "TableStyleMedium2"
    lo.ListColumns("job_posted_date").DataBodyRange.NumberFormat = "yyyy-mm-dd"
    lo.ListColumns("salary_year_avg").DataBodyRange.NumberFormat = "#,##0"
    lo.ListColumns("salary_hour_avg").DataBodyRange.NumberFormat = "#,##0.00"
    ws.Columns("A:U").ColumnWidth = 18
    ws.Columns("C:D").ColumnWidth = 30
    ws.Tab.Color = RGB(148, 163, 184)

    mLog = "Source rows read: " & Format$(nR - 1, "#,##0") & vbCrLf & _
           "Blank rows removed: " & Format$(nBlank, "#,##0") & vbCrLf & _
           "Exact duplicates removed: " & Format$(nDup, "#,##0") & vbCrLf & _
           "Clean job rows (tblJobs): " & Format$(n, "#,##0") & vbCrLf & _
           "Rows with no annual and no hourly salary (kept): " & Format$(nNoSal, "#,##0") & vbCrLf & _
           "Rows with missing/unreadable date (kept as Unknown): " & Format$(nNoDate, "#,##0") & vbCrLf & _
           "Rows dated outside 2023 (kept): " & Format$(nOutPeriod, "#,##0") & vbCrLf
    Set PrepareCleanData = lo
End Function

Private Function EmpGroupMap(out() As Variant, n As Long) As Object
    Dim cnt As Object, keep As Object, i As Long, k As Variant
    Dim best As String, bestN As Long, pass As Long
    Set cnt = CreateObject("Scripting.Dictionary")
    Set keep = CreateObject("Scripting.Dictionary")
    For i = 1 To n
        k = out(i, 6)
        If cnt.Exists(k) Then cnt(k) = cnt(k) + 1 Else cnt.Add k, 1
    Next i
    For pass = 1 To EMP_TOP
        best = vbNullString: bestN = 0
        For Each k In cnt.Keys
            If Not keep.Exists(k) Then
                If cnt(k) > bestN Then bestN = cnt(k): best = CStr(k)
            End If
        Next k
        If bestN = 0 Then Exit For
        keep.Add best, True
    Next pass
    Set EmpGroupMap = keep
End Function

' Builds tblSkills: one row per job-skill (see design note at the top of the module).
Private Function BuildSkillsData(loJ As ListObject) As ListObject
    Dim aID As Variant, aSk As Variant, aCat As Variant, aCty As Variant, aSch As Variant
    Dim aGrp As Variant, aWfh As Variant, aRT As Variant, aMon As Variant, aVia As Variant
    Dim aCo As Variant, aYr As Variant, aHr As Variant, aRem As Variant
    Dim parsed() As Variant, out() As Variant, sk As Variant, hdr As Variant
    Dim n As Long, i As Long, k As Long, p As Long, cnt As Long
    Dim total As Long, nNo As Long, hasSk As Boolean
    Dim ws As Worksheet, lo As ListObject

    aID = ColVals(loJ, "JobID"):                 aSk = ColVals(loJ, "job_skills")
    aCat = ColVals(loJ, "job_title_short"):      aCty = ColVals(loJ, "job_country")
    aSch = ColVals(loJ, "job_schedule_type"):    aGrp = ColVals(loJ, "EmploymentGroup")
    aWfh = ColVals(loJ, "job_work_from_home"):   aRT = ColVals(loJ, "RemoteType")
    aMon = ColVals(loJ, "Month"):                aVia = ColVals(loJ, "job_via")
    aCo = ColVals(loJ, "company_name"):          aYr = ColVals(loJ, "salary_year_avg")
    aHr = ColVals(loJ, "salary_hour_avg"):       aRem = ColVals(loJ, "IsRemote")
    n = UBound(aID, 1)

    ReDim parsed(1 To n)
    For i = 1 To n
        sk = ParseSkills(aSk(i, 1))
        If IsEmpty(sk) Then
            nNo = nNo + 1
            total = total + 1                      ' one placeholder row keeps the job in the model
        Else
            parsed(i) = sk
            total = total + UBound(sk) + 1
        End If
    Next i
    If total > MAX_ROWS Then Err.Raise vbObjectError + 1021, "BuildSkillsData", _
        "tblSkills would need " & Format$(total, "#,##0") & " rows, above Excel's worksheet limit. Use a smaller extract."

    ReDim out(1 To total, 1 To NSK)
    k = 0
    For i = 1 To n
        If IsEmpty(parsed(i)) Then
            cnt = 1: hasSk = False
        Else
            sk = parsed(i): cnt = UBound(sk) + 1: hasSk = True
        End If
        For p = 0 To cnt - 1
            k = k + 1
            out(k, 1) = aID(i, 1)
            If hasSk Then
                out(k, 2) = sk(p): out(k, 3) = 1                   ' skill, HasSkill
            Else
                out(k, 2) = NO_SKILL: out(k, 3) = 0
            End If
            If p = 0 Then                                          ' job-level values only once per job
                out(k, 4) = 1                                      ' JobFlag
                out(k, 14) = aYr(i, 1)                             ' salary_year_avg (blank stays blank)
                out(k, 15) = aHr(i, 1)                             ' salary_hour_avg
                out(k, 16) = aRem(i, 1)                            ' RemoteFlag
            Else
                out(k, 4) = 0
                out(k, 16) = 0
            End If
            out(k, 5) = aCat(i, 1)
            out(k, 6) = aCty(i, 1)
            out(k, 7) = aSch(i, 1)
            out(k, 8) = aGrp(i, 1)
            out(k, 9) = aWfh(i, 1)
            out(k, 10) = aRT(i, 1)
            out(k, 11) = aMon(i, 1)
            out(k, 12) = aVia(i, 1)
            out(k, 13) = aCo(i, 1)
        Next p
    Next i
    Erase parsed

    Set ws = loJ.Parent.Parent.Worksheets.Add(After:=loJ.Parent.Parent.Worksheets(loJ.Parent.Parent.Worksheets.Count))
    ws.Name = WS_SKILLS
    ws.Range("B:B,E:M").NumberFormat = "@"
    hdr = Array("JobID", "skill", "HasSkill", "JobFlag", "job_title_short", "job_country", _
        "job_schedule_type", "EmploymentGroup", "job_work_from_home", "RemoteType", "Month", _
        "job_via", "company_name", "salary_year_avg", "salary_hour_avg", "RemoteFlag")
    For i = 0 To NSK - 1
        ws.Cells(1, i + 1).Value = hdr(i)
    Next i
    ws.Range("A2").Resize(total, NSK).Value = out
    Erase out

    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1").Resize(total + 1, NSK), , xlYes)
    lo.Name = TBL_SKILLS
    lo.TableStyle = "TableStyleMedium2"
    lo.ListColumns("salary_year_avg").DataBodyRange.NumberFormat = "#,##0"
    lo.ListColumns("salary_hour_avg").DataBodyRange.NumberFormat = "#,##0.00"
    ws.Columns("A:P").ColumnWidth = 18
    ws.Tab.Color = RGB(148, 163, 184)

    mLog = mLog & "Rows in tblSkills (one per job-skill): " & Format$(total, "#,##0") & vbCrLf & _
           "Jobs with no skills listed (1 placeholder row each): " & Format$(nNo, "#,##0") & vbCrLf
    Set BuildSkillsData = lo
End Function

' Returns a 0-based array of unique, lower-cased skills, or Empty if none.
Private Function ParseSkills(ByVal s As Variant) As Variant
    Dim t As String, parts() As String, res() As String
    Dim i As Long, j As Long, cnt As Long, p As String, dup As Boolean

    ParseSkills = Empty
    If IsError(s) Or IsEmpty(s) Then Exit Function
    t = Trim$(CStr(s))
    If Len(t) = 0 Then Exit Function
    Select Case LCase$(t)
        Case "none", "nan", "null", "[]", "n/a": Exit Function
    End Select
    t = Replace(t, "[", vbNullString)
    t = Replace(t, "]", vbNullString)
    t = Replace(t, "'", vbNullString)
    t = Replace(t, Chr$(34), vbNullString)
    parts = Split(t, ",")
    ReDim res(0 To UBound(parts))
    For i = 0 To UBound(parts)
        p = LCase$(Trim$(parts(i)))
        If Len(p) > 0 And p <> "none" And p <> "nan" Then
            dup = False
            For j = 0 To cnt - 1
                If res(j) = p Then dup = True: Exit For
            Next j
            If Not dup Then res(cnt) = p: cnt = cnt + 1
        End If
    Next i
    If cnt = 0 Then Exit Function
    ReDim Preserve res(0 To cnt - 1)
    ParseSkills = res
End Function

'------------------------------------------------------------------------------
' PIVOT TABLES (all from tblSkills, one shared PivotCache)
'------------------------------------------------------------------------------
Private Sub BuildPivotSheet(wb As Workbook, loS As ListObject)
    Dim ws As Worksheet, pc As PivotCache, slot As Long
    Dim pt As PivotTable, df As PivotField

    Set ws = wb.Worksheets.Add(Before:=wb.Worksheets(WS_CLEAN))
    ws.Name = WS_PIVOT
    ws.Range("A1").Value = "Pivot analysis - rebuilt by BuildJobsDashboard. The Dashboard slicers drive every table on this sheet."
    ws.Range("A1").Font.Bold = True
    ws.Range("A2").Value = "Postings = SUM(JobFlag), skills = SUM(HasSkill), salaries = AVERAGE of the first-row-only salary columns (blanks ignored)."
    ws.Range("A2").Font.Italic = True
    ws.Tab.Color = RGB(37, 99, 235)
    slot = 1

    mWhere = "creating the PivotCache from " & loS.Name
    Set pc = wb.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=loS.Name, Version:=xlPivotTableVersion15)

    Call RowPivot(pc, ws, slot, "pvtMonthly", "1. Monthly Job Postings", "Month", "JobFlag", "Job Postings", xlSum, "#,##0", True, 0, False)
    Call RowPivot(pc, ws, slot, "pvtCountry", "2. Job Postings by Country", "job_country", "JobFlag", "Job Postings", xlSum, "#,##0", False, 0, False)
    mPivots("pvtCountry").ColumnGrand = False        ' no total row: the KPI counts rows in this pivot
    Call RowPivot(pc, ws, slot, "pvtCountryTop10", "2b. Top 10 Countries (chart source)", "job_country", "JobFlag", "Job Postings", xlSum, "#,##0", False, 10, False)
    Call RowPivot(pc, ws, slot, "pvtCategory", "3. Job Postings by Job Category", "job_title_short", "JobFlag", "Job Postings", xlSum, "#,##0", False, 0, False)
    Call RowPivot(pc, ws, slot, "pvtAnnual", "4. Avg Annual Salary (USD) by Category", "job_title_short", "salary_year_avg", "Avg Annual Salary (USD)", xlAverage, "$#,##0", False, 0, True)
    Call RowPivot(pc, ws, slot, "pvtHourly", "5. Avg Hourly Salary (USD) by Category", "job_title_short", "salary_hour_avg", "Avg Hourly Salary (USD)", xlAverage, "$#,##0.00", False, 0, True)
    Call RowPivot(pc, ws, slot, "pvtEmployment", "6. Employment Type (all types)", "job_schedule_type", "JobFlag", "Job Postings", xlSum, "#,##0", False, 0, False)
    Call RowPivot(pc, ws, slot, "pvtEmpGroup", "6b. Employment Groups (donut source)", "EmploymentGroup", "JobFlag", "Job Postings", xlSum, "#,##0", False, 0, False)
    Call RowPivot(pc, ws, slot, "pvtRemote", "7. Remote vs Non-Remote", "RemoteType", "JobFlag", "Job Postings", xlSum, "#,##0", False, 0, False)
    Call RowPivot(pc, ws, slot, "pvtPlatform", "8. Job Posting Platform (job_via)", "job_via", "JobFlag", "Job Postings", xlSum, "#,##0", False, 0, False)
    Call RowPivot(pc, ws, slot, "pvtCompanies", "9. Top 15 Companies", "company_name", "JobFlag", "Job Postings", xlSum, "#,##0", False, 15, False)
    Call RowPivot(pc, ws, slot, "pvtSkills", "10. Skill Frequency (all skills)", "skill", "HasSkill", "Skill Mentions", xlSum, "#,##0", False, 0, True)
    Call RowPivot(pc, ws, slot, "pvtSkillsTop10", "10b. Top 10 Skills (chart source)", "skill", "HasSkill", "Skill Mentions", xlSum, "#,##0", False, 10, True)

    ' KPI source: no row fields, six data fields. GETPIVOTDATA on the Dashboard reads it.
    mWhere = "PivotTable pvtKPI"
    Set pt = NewPivot(pc, ws, slot, "pvtKPI", "KPI source (feeds the Dashboard cards)")
    pt.AddDataField pt.PivotFields("JobFlag"), "Total Postings", xlSum
    Set df = pt.AddDataField(pt.PivotFields("salary_year_avg"), "Avg Annual Salary (USD)", xlAverage)
    df.NumberFormat = "$#,##0"
    Set df = pt.AddDataField(pt.PivotFields("salary_hour_avg"), "Avg Hourly Salary (USD)", xlAverage)
    df.NumberFormat = "$#,##0.00"
    pt.AddDataField pt.PivotFields("RemoteFlag"), "Remote Postings", xlSum
    pt.AddDataField pt.PivotFields("salary_year_avg"), "Annual Salary Records", xlCount
    pt.AddDataField pt.PivotFields("salary_hour_avg"), "Hourly Salary Records", xlCount
    mPivots.Add pt, "pvtKPI"
    ws.Range(ws.Columns(1 + (slot - 2) * 3), ws.Columns(6 + (slot - 2) * 3)).ColumnWidth = 22
End Sub

Private Function NewPivot(pc As PivotCache, ws As Worksheet, ByRef slot As Long, _
        nm As String, ttl As String) As PivotTable
    Dim col As Long, pt As PivotTable
    col = 1 + (slot - 1) * 3                         ' each pivot gets its own column block
    With ws.Cells(4, col)
        .Value = ttl
        .Font.Bold = True
        .Font.Color = RGB(23, 43, 77)
    End With
    Set pt = pc.CreatePivotTable(TableDestination:=ws.Cells(6, col), TableName:=nm)
    pt.RowAxisLayout xlTabularRow
    pt.HasAutoFormat = False
    pt.TableStyle2 = "PivotStyleMedium2"
    ws.Columns(col).ColumnWidth = 30
    ws.Columns(col + 1).ColumnWidth = 22
    ws.Columns(col + 2).ColumnWidth = 3
    slot = slot + 1
    Set NewPivot = pt
End Function

' One row field + one data field. Sorted by label (ascLabel) or by value, descending.
' topN > 0 adds a Top-N filter; positiveOnly hides rows whose value is blank/0.
Private Function RowPivot(pc As PivotCache, ws As Worksheet, ByRef slot As Long, _
        nm As String, ttl As String, rowFld As String, dataFld As String, caption As String, _
        fn As XlConsolidationFunction, numFmt As String, ascLabel As Boolean, _
        topN As Long, positiveOnly As Boolean) As PivotTable
    Dim pt As PivotTable, pf As PivotField, df As PivotField

    mWhere = "PivotTable " & nm
    Set pt = NewPivot(pc, ws, slot, nm, ttl)
    Set pf = pt.PivotFields(rowFld)
    pf.Orientation = xlRowField
    Set df = pt.AddDataField(pt.PivotFields(dataFld), caption, fn)
    df.NumberFormat = numFmt
    If ascLabel Then
        pf.AutoSort xlAscending, rowFld
    Else
        pf.AutoSort xlDescending, caption
    End If
    ' A field can carry only ONE value filter, so Top-N wins over "greater than 0".
    ' A filter failure is logged instead of stopping the build (the pivot still works).
    mWhere = "filter on " & nm
    On Error Resume Next
    If topN > 0 Then
        pf.PivotFilters.Add Type:=xlTopCount, DataField:=df, Value1:=topN
    ElseIf positiveOnly Then
        pf.PivotFilters.Add Type:=xlValueIsGreaterThan, DataField:=df, Value1:=0
    End If
    If Err.Number <> 0 Then mLog = mLog & "Note: filter skipped on " & nm & " (" & Err.Description & ")" & vbCrLf
    On Error GoTo 0
    mPivots.Add pt, nm
    Set RowPivot = pt
End Function

'------------------------------------------------------------------------------
' DASHBOARD
'------------------------------------------------------------------------------
Private Function BuildDashboardSheet(wb As Workbook) As Worksheet
    Dim ws As Worksheet, ch As Chart, others As New Collection, nm As Variant
    Dim x0 As Double, totW As Double, gap As Double, cw As Double, chH As Double
    Dim t1 As Double, t2 As Double, t3 As Double

    Set ws = wb.Worksheets.Add(Before:=wb.Worksheets(1))
    ws.Name = WS_DASH
    ws.Tab.Color = RGB(23, 43, 77)
    ws.Cells.Interior.Color = RGB(241, 245, 249)
    ws.Cells.Font.Name = "Segoe UI"
    ws.Cells.Font.Size = 10
    ws.Columns("A").ColumnWidth = 2
    ws.Columns("B:C").ColumnWidth = 16          ' filter sidebar
    ws.Columns("D").ColumnWidth = 2
    ws.Columns("E:P").ColumnWidth = 14          ' content area (12 columns)
    ws.Columns("Q").ColumnWidth = 2
    ws.Rows("1:120").RowHeight = 15
    ws.Rows(1).RowHeight = 8
    ws.Rows(2).RowHeight = 44
    ws.Rows(3).RowHeight = 24
    ws.Rows(4).RowHeight = 10
    ws.Rows(5).RowHeight = 22
    ws.Rows(6).RowHeight = 40
    ws.Rows(7).RowHeight = 20
    ws.Rows(8).RowHeight = 8
    ws.Rows(9).RowHeight = 26
    ws.Rows(10).RowHeight = 10

    ' Title and subtitle
    With ws.Range("B2:P2")
        .Merge
        .Value = "Data Jobs & Salary Analytics Dashboard"
        .Font.Size = 26: .Font.Bold = True: .Font.Color = vbWhite
        .Interior.Color = RGB(23, 43, 77)
        .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter: .IndentLevel = 1
    End With
    With ws.Range("B3:P3")
        .Merge
        .Value = "January 1, 2023 - December 31, 2023   |   All countries   |   Salaries in USD   |   Annual and hourly pay are never combined"
        .Font.Size = 11: .Font.Color = RGB(203, 213, 225)
        .Interior.Color = RGB(30, 58, 110)
        .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter: .IndentLevel = 1
    End With

    mWhere = "KPI cards"
    BuildKpiCards ws
    mWhere = "insight strip"
    BuildInsightStrip ws

    With ws.Range("B5:C5")
        .Merge
        .Value = "FILTERS"
        .Font.Bold = True: .Font.Color = vbWhite: .Font.Size = 10
        .Interior.Color = RGB(30, 58, 110)
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    With ws.Range("B65:P65")
        .Merge
        .Value = "Source: Sheet1 (raw data unchanged). Exact duplicates removed; missing salaries kept blank and excluded from averages. All filters apply to every KPI, chart and PivotTable."
        .Font.Italic = True: .Font.Size = 9: .Font.Color = RGB(100, 116, 139)
    End With

    ' Geometry in points
    x0 = ws.Range("E1").Left
    totW = ws.Range("E1:P1").Width
    gap = 12
    cw = (totW - 2 * gap) / 3
    chH = 255
    t1 = ws.Rows(11).Top: t2 = ws.Rows(29).Top: t3 = ws.Rows(47).Top

    ' Row 1: trend (2 slots) + remote donut
    Set ch = PivotChart(ws, mPivots("pvtMonthly"), "chTrend", xlLineMarkers, x0, t1, 2 * cw + gap, chH)
    FormatChart ch, "Monthly Job Posting Trend", "Month (2023)", "Job postings", "#,##0", "line", RGB(37, 99, 235)
    Set ch = PivotChart(ws, mPivots("pvtRemote"), "chRemote", xlDoughnut, x0 + 2 * (cw + gap), t1, cw, chH)
    FormatDonut ch, "Remote vs Non-Remote Jobs"

    ' Row 2: countries, categories, employment
    Set ch = PivotChart(ws, mPivots("pvtCountryTop10"), "chCountries", xlBarClustered, x0, t2, cw, chH)
    FormatChart ch, "Top 10 Countries by Job Postings", "Country", "Job postings", "#,##0", "barh", RGB(13, 148, 136)
    Set ch = PivotChart(ws, mPivots("pvtCategory"), "chCategory", xlColumnClustered, x0 + cw + gap, t2, cw, chH)
    FormatChart ch, "Job Postings by Job Category", "Job category", "Job postings", "#,##0", "col", RGB(245, 158, 11)
    Set ch = PivotChart(ws, mPivots("pvtEmpGroup"), "chEmployment", xlDoughnut, x0 + 2 * (cw + gap), t2, cw, chH)
    FormatDonut ch, "Employment Type Distribution"

    ' Row 3: salaries and skills
    Set ch = PivotChart(ws, mPivots("pvtAnnual"), "chAnnual", xlBarClustered, x0, t3, cw, chH)
    FormatChart ch, "Avg Annual Salary by Category (USD)", "Job category", "Avg annual salary (USD)", "$#,##0", "barh", RGB(124, 58, 237)
    Set ch = PivotChart(ws, mPivots("pvtHourly"), "chHourly", xlBarClustered, x0 + cw + gap, t3, cw, chH)
    FormatChart ch, "Avg Hourly Salary by Category (USD)", "Job category", "Avg hourly salary (USD)", "$#,##0.00", "barh", RGB(219, 39, 119)
    Set ch = PivotChart(ws, mPivots("pvtSkillsTop10"), "chSkills", xlBarClustered, x0 + 2 * (cw + gap), t3, cw, chH)
    FormatChart ch, "Top 10 Most In-Demand Skills", "Skill", "Skill mentions", "#,##0", "barh", RGB(5, 150, 105)

    ' One slicer cache per field, connected to EVERY PivotTable (single shared PivotCache).
    For Each nm In Array("pvtCountry", "pvtCountryTop10", "pvtCategory", "pvtAnnual", "pvtHourly", _
                         "pvtEmployment", "pvtEmpGroup", "pvtRemote", "pvtPlatform", "pvtCompanies", _
                         "pvtSkills", "pvtSkillsTop10", "pvtKPI")
        others.Add mPivots(CStr(nm))
    Next nm
    AddSlicers wb, ws, mPivots("pvtMonthly"), others, ws.Range("B1").Left, ws.Rows(6).Top, ws.Range("B1:C1").Width

    Set BuildDashboardSheet = ws
End Function

Private Sub BuildKpiCards(ws As Worksheet)
    Dim lbl As Variant, fmt As Variant, acc As Variant
    Dim frm(0 To 5) As String, sub_(0 To 5) As String
    Dim ref As String, i As Long, c As Long
    Dim ptC As PivotTable, r0 As Long, cD As String, cL As String, sp As String

    sp = "'" & WS_PIVOT & "'!"
    ref = sp & mPivots("pvtKPI").TableRange1.Cells(1, 1).Address(True, True)
    Set ptC = mPivots("pvtCountry")
    r0 = ptC.DataBodyRange.Row
    cD = ColLetter(ptC.DataBodyRange.Column)
    cL = ColLetter(ptC.DataBodyRange.Column - 1)

    lbl = Array("TOTAL JOB POSTINGS", "AVG ANNUAL SALARY (USD)", "AVG HOURLY SALARY (USD)", _
                "TOTAL COUNTRIES", "REMOTE JOB POSTINGS", "REMOTE JOB %")
    fmt = Array("#,##0", "$#,##0", "$#,##0.00", "#,##0", "#,##0", "0.0%")
    acc = Array(RGB(37, 99, 235), RGB(124, 58, 237), RGB(219, 39, 119), RGB(13, 148, 136), RGB(245, 158, 11), RGB(5, 150, 105))

    frm(0) = "=IFERROR(GETPIVOTDATA(""Total Postings""," & ref & "),0)"
    frm(1) = "=IFERROR(GETPIVOTDATA(""Avg Annual Salary (USD)""," & ref & "),""N/A"")"
    frm(2) = "=IFERROR(GETPIVOTDATA(""Avg Hourly Salary (USD)""," & ref & "),""N/A"")"
    ' Countries = rows in the country pivot (follows the slicers), excluding "Not Specified"
    frm(3) = "=COUNT(" & sp & "$" & cD & "$" & r0 & ":$" & cD & "$1048576)-COUNTIF(" & sp & "$" & cL & "$" & r0 & ":$" & cL & "$1048576,""" & NOT_SPEC & """)"
    frm(4) = "=IFERROR(GETPIVOTDATA(""Remote Postings""," & ref & "),0)"
    frm(5) = "=IFERROR(M6/E6,0)"                 ' remote postings / total postings

    sub_(0) = "unique postings (duplicates removed)"
    sub_(1) = "=IFERROR(TEXT(GETPIVOTDATA(""Annual Salary Records""," & ref & "),""#,##0"")&"" postings with annual pay"","""")"
    sub_(2) = "=IFERROR(TEXT(GETPIVOTDATA(""Hourly Salary Records""," & ref & "),""#,##0"")&"" postings with hourly pay"","""")"
    sub_(3) = "with at least one posting"
    sub_(4) = "=""of ""&TEXT(E6,""#,##0"")&"" postings"""
    sub_(5) = "remote / total postings"

    For i = 0 To 5
        c = 5 + i * 2                            ' cards start at column E, two columns each
        With ws.Range(ws.Cells(5, c), ws.Cells(5, c + 1))
            .Merge
            .Value = lbl(i)
            .Font.Size = 9: .Font.Bold = True: .Font.Color = RGB(100, 116, 139)
            .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        End With
        With ws.Range(ws.Cells(6, c), ws.Cells(6, c + 1))
            .Merge
            .Formula = frm(i)
            .NumberFormat = fmt(i)
            .Font.Size = 22: .Font.Bold = True: .Font.Color = acc(i)
            .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        End With
        With ws.Range(ws.Cells(7, c), ws.Cells(7, c + 1))
            .Merge
            If Left$(sub_(i), 1) = "=" Then .Formula = sub_(i) Else .Value = sub_(i)
            .Font.Size = 8: .Font.Italic = True: .Font.Color = RGB(100, 116, 139)
            .HorizontalAlignment = xlCenter: .VerticalAlignment = xlTop
        End With
        With ws.Range(ws.Cells(5, c), ws.Cells(7, c + 1))
            .Interior.Color = vbWhite
            .Borders(xlEdgeLeft).Color = RGB(241, 245, 249): .Borders(xlEdgeLeft).Weight = xlThick
            .Borders(xlEdgeRight).Color = RGB(241, 245, 249): .Borders(xlEdgeRight).Weight = xlThick
        End With
        With ws.Range(ws.Cells(5, c), ws.Cells(5, c + 1)).Borders(xlEdgeTop)
            .Color = acc(i): .Weight = xlThick
        End With
    Next i
End Sub

' One-line headline built from the first row of the (sorted) pivots, so it follows the slicers.
Private Sub BuildInsightStrip(ws As Worksheet)
    Dim lc As String, lk As String, la As String, va As String, ls As String, f As String

    lc = FirstCellRef(mPivots("pvtCountry"), False)
    lk = FirstCellRef(mPivots("pvtCategory"), False)
    la = FirstCellRef(mPivots("pvtAnnual"), False)
    va = FirstCellRef(mPivots("pvtAnnual"), True)
    ls = FirstCellRef(mPivots("pvtSkills"), False)

    f = "=""Top country: ""&IF(" & lc & "="""",""-""," & lc & ")" & _
        "&""     |     Top category: ""&IF(" & lk & "="""",""-""," & lk & ")" & _
        "&""     |     Highest-paying category (avg annual): ""&IF(" & la & "="""",""-""," & la & "&"" (""&TEXT(" & va & ",""$#,##0"")&"")"")" & _
        "&""     |     Most in-demand skill: ""&IF(" & ls & "="""",""-""," & ls & ")"
    With ws.Range("E9:P9")
        .Merge
        .Formula = f
        .Interior.Color = RGB(219, 234, 254)
        .Font.Size = 10: .Font.Bold = True: .Font.Color = RGB(30, 58, 110)
        .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter: .IndentLevel = 1
    End With
End Sub

Private Function FirstCellRef(pt As PivotTable, isValue As Boolean) As String
    Dim c As Long
    c = pt.DataBodyRange.Column
    If Not isValue Then c = c - 1
    FirstCellRef = "'" & WS_PIVOT & "'!$" & ColLetter(c) & "$" & pt.DataBodyRange.Row
End Function

Private Function PivotChart(ws As Worksheet, pt As PivotTable, nm As String, ct As XlChartType, _
        l As Double, t As Double, w As Double, h As Double) As Chart
    Dim co As ChartObject
    mWhere = "chart " & nm
    Set co = ws.ChartObjects.Add(l, t, w, h)
    co.Name = nm
    co.Chart.SetSourceData Source:=pt.TableRange1    ' PivotTable source => PivotChart
    co.Chart.ChartType = ct
    Set PivotChart = co.Chart
End Function

' kind: "line", "col" or "barh". Cosmetic settings only, so individual failures are ignored.
Private Sub FormatChart(ch As Chart, ttl As String, catTtl As String, valTtl As String, _
        valFmt As String, kind As String, clr As Long)
    On Error Resume Next
    With ch
        .ShowAllFieldButtons = False
        .HasLegend = False
        .HasTitle = True
        .ChartTitle.Text = ttl
        .ChartTitle.Font.Size = 12
        .ChartTitle.Font.Bold = True
        .ChartTitle.Font.Color = RGB(23, 43, 77)
        .ChartArea.Font.Name = "Segoe UI"
        .ChartArea.Format.Fill.ForeColor.RGB = vbWhite
        .ChartArea.Format.Line.ForeColor.RGB = RGB(226, 232, 240)
        .Axes(xlCategory).HasTitle = True
        .Axes(xlCategory).AxisTitle.Text = catTtl
        .Axes(xlValue).HasTitle = True
        .Axes(xlValue).AxisTitle.Text = valTtl
        .Axes(xlValue).TickLabels.NumberFormat = valFmt
        .Axes(xlValue).MajorGridlines.Format.Line.ForeColor.RGB = RGB(226, 232, 240)
        With .SeriesCollection(1)
            If kind = "line" Then
                .Format.Line.ForeColor.RGB = clr
                .Format.Line.Weight = 2.5
                .MarkerBackgroundColor = clr
                .MarkerForegroundColor = clr
            Else
                .Format.Fill.ForeColor.RGB = clr
            End If
            .HasDataLabels = True
            .DataLabels.NumberFormat = valFmt
            .DataLabels.Font.Size = 8
        End With
        If kind = "barh" Then                      ' largest value on top, value axis at the bottom
            .Axes(xlCategory).ReversePlotOrder = True
            .Axes(xlCategory).Crosses = xlMaximum
        End If
        If kind = "col" Then .Axes(xlCategory).TickLabels.Orientation = 45
        If kind = "line" Then .SeriesCollection(1).DataLabels.Position = xlLabelPositionAbove
    End With
    On Error GoTo 0
End Sub

Private Sub FormatDonut(ch As Chart, ttl As String)
    On Error Resume Next
    With ch
        .ShowAllFieldButtons = False
        .HasTitle = True
        .ChartTitle.Text = ttl
        .ChartTitle.Font.Size = 12
        .ChartTitle.Font.Bold = True
        .ChartTitle.Font.Color = RGB(23, 43, 77)
        .ChartArea.Font.Name = "Segoe UI"
        .ChartArea.Format.Fill.ForeColor.RGB = vbWhite
        .ChartArea.Format.Line.ForeColor.RGB = RGB(226, 232, 240)
        .HasLegend = True
        .Legend.Position = xlLegendPositionBottom
        .Legend.Font.Size = 8
        .ChartGroups(1).DoughnutHoleSize = 55
        .SeriesCollection(1).HasDataLabels = True
        With .SeriesCollection(1).DataLabels
            .ShowPercentage = True
            .ShowValue = False
            .ShowCategoryName = False
            .NumberFormat = "0.0%"
            .Font.Size = 8
        End With
    End With
    On Error GoTo 0
End Sub

' Five slicers stacked in the left sidebar. Each SlicerCache is created from the anchor
' PivotTable and connected to all the other PivotTables (same PivotCache, so this works).
Private Sub AddSlicers(wb As Workbook, ws As Worksheet, anchor As PivotTable, others As Collection, _
        x As Double, y As Double, w As Double)
    Dim flds As Variant, caps As Variant, hts As Variant, cols As Variant
    Dim i As Long, sc As SlicerCache, sl As Slicer, pt As Variant, gap As Double

    flds = Array("job_country", "job_title_short", "job_schedule_type", "job_work_from_home", "Month")
    caps = Array("Country", "Job Category", "Employment Type", "Remote Work", "Month")
    hts = Array(240, 175, 200, 70, 170)
    cols = Array(1, 1, 1, 2, 2)
    gap = 8

    For i = 0 To 4
        mWhere = "slicer " & flds(i)
        Set sc = wb.SlicerCaches.Add2(anchor, flds(i), "scJ_" & flds(i))
        For Each pt In others
            sc.PivotTables.AddPivotTable pt
        Next pt
        Set sl = sc.Slicers.Add(ws, , "sl_" & flds(i), caps(i), y, x, w, hts(i))
        sl.NumberOfColumns = cols(i)
        On Error Resume Next
        sl.Style = "SlicerStyleLight1"
        On Error GoTo 0
        y = y + hts(i) + gap
    Next i
End Sub

Private Sub RefreshEverything(wb As Workbook)
    Dim pc As PivotCache
    For Each pc In wb.PivotCaches
        pc.Refresh
    Next pc
    Application.Calculate
End Sub

'------------------------------------------------------------------------------
' SMALL HELPERS
'------------------------------------------------------------------------------
Private Function SheetExists(wb As Workbook, nm As String) As Boolean
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If StrComp(ws.Name, nm, vbTextCompare) = 0 Then SheetExists = True: Exit Function
    Next ws
End Function

Private Function ColLetter(ByVal n As Long) As String
    ColLetter = Split(ThisWorkbook.Worksheets(1).Cells(1, n).Address(True, False), "$")(0)
End Function

Private Function ColVals(lo As ListObject, nm As String) As Variant
    Dim v As Variant, a() As Variant
    v = lo.ListColumns(nm).DataBodyRange.Value
    If IsArray(v) Then
        ColVals = v
    Else
        ReDim a(1 To 1, 1 To 1)
        a(1, 1) = v
        ColVals = a
    End If
End Function

Private Function TextOrDefault(ByVal v As Variant) As String
    If IsEmpty(v) Then TextOrDefault = NOT_SPEC Else TextOrDefault = Trim$(CStr(v))
End Function

' Normalises job_work_from_home to "TRUE" / "FALSE" / "Not Specified".
Private Function WfhText(ByVal v As Variant) As String
    WfhText = NOT_SPEC
    If IsEmpty(v) Then Exit Function
    If VarType(v) = vbBoolean Then
        If v Then WfhText = "TRUE" Else WfhText = "FALSE"
    ElseIf VarType(v) = vbString Then
        Select Case UCase$(Trim$(CStr(v)))
            Case "TRUE", "YES", "Y", "T", "1": WfhText = "TRUE"
            Case "FALSE", "NO", "N", "F", "0": WfhText = "FALSE"
        End Select
    ElseIf IsNumeric(v) Then
        If v = 1 Then WfhText = "TRUE"
        If v = 0 Then WfhText = "FALSE"
    End If
End Function

' Salary values: numeric stays numeric, anything else (including blank) stays blank.
Private Function ToNumber(ByVal v As Variant) As Variant
    Dim s As String
    ToNumber = Empty
    If IsEmpty(v) Then Exit Function
    Select Case VarType(v)
        Case vbDouble, vbSingle, vbLong, vbInteger, vbCurrency
            ToNumber = CDbl(v)
        Case vbString
            s = Replace(Replace(Replace(Trim$(CStr(v)), "$", vbNullString), ",", vbNullString), " ", vbNullString)
            If Len(s) > 0 Then
                If IsNumeric(s) Then ToNumber = Val(s)   ' Val is locale-independent
            End If
    End Select
End Function

' Returns a real Date (time stripped), or Empty if the value cannot be read as a date.
Private Function ParseDate(ByVal v As Variant) As Variant
    Dim s As String, y As Long, m As Long, dd As Long
    ParseDate = Empty
    If IsEmpty(v) Then Exit Function
    Select Case VarType(v)
        Case vbDate
            ParseDate = DateSerial(Year(v), Month(v), Day(v))
        Case vbDouble, vbSingle, vbLong, vbInteger, vbCurrency
            If v > 0 Then ParseDate = CDate(Int(CDbl(v)))
        Case vbString
            s = Trim$(CStr(v))
            If Len(s) >= 10 Then
                If Mid$(s, 5, 1) = "-" And Mid$(s, 8, 1) = "-" Then
                    If IsNumeric(Left$(s, 4)) And IsNumeric(Mid$(s, 6, 2)) And IsNumeric(Mid$(s, 9, 2)) Then
                        y = CLng(Left$(s, 4)): m = CLng(Mid$(s, 6, 2)): dd = CLng(Mid$(s, 9, 2))
                        If m >= 1 And m <= 12 And dd >= 1 And dd <= 31 Then
                            ParseDate = DateSerial(y, m, dd)    ' ISO yyyy-mm-dd, locale-independent
                            Exit Function
                        End If
                    End If
                End If
            End If
            If IsDate(s) Then ParseDate = CDate(Int(CDbl(CDate(s))))
    End Select
End Function
