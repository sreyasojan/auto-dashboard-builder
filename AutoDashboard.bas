Attribute VB_Name = "AutoDashboard"
Option Explicit

' =====================================================================
'  AUTO DASHBOARD BUILDER
'  Run BuildDashboard on a data sheet (click a cell inside the data first).
'  Run RefreshDashboard after the data changed.
'  Needs: Windows desktop Excel (slicers, timelines, sparklines).
' =====================================================================

' ===== settings =====
Const THEME_ACCENT As Long = 6              ' 1-6 = which theme accent colour the dashboard uses (6 = green in the Office themes)
Const TREND_COLORS As Boolean = False       ' True = green up arrow / red down arrow on the KPI cards
Const ASK_WHERE_TO_SAVE As Boolean = True   ' True = a Save dialog for PDF / PNG; False = save next to the workbook
Const ASK_TITLE As Boolean = True           ' True = ask for the dashboard title (suggestion filled in)
Const MONTH_COL As String = "Month (Auto)"
Const DAY_COL As String = "Date Only (Auto)"
Const WEEK_COL As String = "Weekday (Auto)"
Const YEAR_COL As String = "Year (Auto)"
Const DASH_ZOOM As Long = 0                 ' 0 = fit the top of the dashboard to the window, or e.g. 55
Const MAX_DISTINCT As Long = 500            ' a text column with more different values than this is ignored
Const MAX_PER_FIELD As Long = 2             ' at most this many charts for one field (e.g. Ship Mode)
Const FLAT_PCT As Double = 0.1              ' a chart of averages whose bars differ by less than this (10%) is skipped
Const AUTO_AVG_SMALL_RANGE As Boolean = True ' True = a column of values 0-100 with many different values (scores, grades) is averaged, not summed
Const UNIT_W As Double = 2.33               ' width of one narrow grid column (about 16 points)
Const DQ_ISSUES As String = "$C$9"          ' cell on the DQ sheet that holds "columns with issues"
Const INS_COL As Long = 71                  ' first column of the hidden insight pivots on the Calc sheet
Const SP_COL As Long = 87                   ' column of the hidden sparkline pivot on the Calc sheet
Const BLK_COL As Long = 94                  ' column of the sparkline data block on the Calc sheet
Const NATURAL_LIST As String = "|morning|afternoon|evening|night|midnight|" & _
    "monday|tuesday|wednesday|thursday|friday|saturday|sunday|mon|tue|wed|thu|fri|sat|sun|" & _
    "january|february|march|april|may|june|july|august|september|october|november|december|" & _
    "jan|feb|mar|apr|jun|jul|aug|sep|oct|nov|dec|"

Private wb As Workbook

' ----- names for the sheet we are working on (set by SetContext) -----
Private gSrc As Worksheet
Private gLo As ListObject
Private gKey As String, gTbl As String, gDash As String, gCalc As String, gBack As String, gDQ As String
Private gTitle As String

' ----- detected layout (filled automatically) -----
Private gHdr() As String, gKind() As String, gAgg() As String, gFmt() As String
Private gDist() As Long, gMaxLen() As Long
Private gNumCat() As Boolean, gNatural() As Boolean, gHasFrac() As Boolean
Private gCols As Long
Private gMeas(1 To 5) As Long, gNMeas As Long
Private gCats(1 To 8) As Long, gNCats As Long
Private gSl(1 To 5) As Long, gNSl As Long
Private gDate As Long, gGrain As String, gTrendField As String
Private gMin As Double, gMax As Double
Private gNSpec As Long
Private gFixedDates As String
Private sKind(1 To 16) As String, sField(1 To 16) As String
Private sMeas(1 To 16) As Long, sType(1 To 16) As Long, sElig(1 To 16) As String
Private sTitle(1 To 16) As String, sPivot(1 To 16) As String
Private sDesc(1 To 16) As Boolean, sTopN(1 To 16) As Long
Private sFmt(1 To 16) As String, sNat(1 To 16) As Boolean, sNF(1 To 16) As String

' ----- hidden "insight" pivots: rankings that ignore the slicer of their own field -----
Private gInsPvF(1 To 4) As String       ' row field
Private gInsPvKind(1 To 4) As String    ' "RANK" (sorted high to low, with total) or "TREND" (over time)
Private gInsPvM(1 To 4) As Long         ' measure (0 = record count)
Private gNInsPv As Long
Private gPvTop1 As Long, gPvTop2 As Long, gPvConc As Long, gPvTrend As Long

' ----- sparklines on the KPI cards -----
Private gSparkK As Long     ' number of periods in the sparkline (0 = no sparklines)

' ----- dashboard grid (filled by PlanLayout) -----
Private gN As Long          ' number of narrow grid columns the dashboard is wide
Private gPerRow As Long     ' charts per row (2, 3 or 4)
Private gr As Long          ' number of chart rows
Private gChartH As Long     ' height of one chart row, in sheet rows
Private gLastRow As Long    ' last sheet row used by the charts
Private gB0 As Long         ' first row under the KPI cards (insights header or slicer strip)
Private gTop As Long        ' first row of the charts
Private gStrip As Long      ' first row of the slicer strip
Private gIns As Long        ' number of insight sentences
Private gInsLine(1 To 6) As String

' =====================================================================
'  THE TWO MACROS YOU RUN
' =====================================================================

' 1. Build (or rebuild) the dashboard for the current sheet
Public Sub BuildDashboard()
    Dim ws As Worksheet, lo As ListObject

    On Error GoTo Fail
    If Not ResolveTarget(ws, lo) Then Exit Sub
    BuildNow ws, lo
    Exit Sub

Fail:
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    MsgBox "Stopped: " & Err.Description, vbExclamation
End Sub

' 2. Refresh after the data was changed or new rows were added
Public Sub RefreshDashboard()
    Dim ws As Worksheet, lo As ListObject

    On Error GoTo Fail
    If Not ResolveTarget(ws, lo) Then Exit Sub
    If lo Is Nothing Or Not SheetExists(gDash) Or Not SheetExists(gCalc) Then
        MsgBox "There is no dashboard for '" & ws.Name & "' yet. Run BuildDashboard first.", vbInformation
        Exit Sub
    End If
    RefreshNow lo
    Exit Sub

Fail:
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    MsgBox "Stopped: " & Err.Description, vbExclamation
End Sub

' =====================================================================
'  MACROS BEHIND THE BUTTONS ON THE DASHBOARD
' =====================================================================

' clears every slicer and the timeline of this dashboard
Public Sub ResetDashboardFilters()
    Dim ws As Worksheet, lo As ListObject, i As Long, sc As SlicerCache, isTl As Boolean

    On Error GoTo Fail
    If Not ResolveTarget(ws, lo) Then Exit Sub
    If Not SheetExists(gDash) Then
        MsgBox "There is no dashboard for '" & ws.Name & "' yet. Run BuildDashboard first.", vbInformation
        Exit Sub
    End If

    Application.ScreenUpdating = False
    For i = 1 To wb.SlicerCaches.Count
        Set sc = wb.SlicerCaches(i)
        If CacheIsOurs(sc) Then
            isTl = False
            On Error Resume Next
            isTl = (sc.SlicerCacheType = xlTimeline)
            On Error GoTo Fail
            If isTl Then
                ClearTimeline sc
            Else
                sc.ClearManualFilter
            End If
        End If
    Next i
    Application.ScreenUpdating = True
    Exit Sub

Fail:
    Application.ScreenUpdating = True
    MsgBox "Reset stopped: " & Err.Description, vbExclamation
End Sub

' saves the dashboard as a one-page PDF (the print setup is made when the dashboard is built)
Public Sub ExportDashboardPDF()
    Dim ws As Worksheet, lo As ListObject, wsD As Worksheet, p As String

    On Error GoTo Fail
    If Not ResolveTarget(ws, lo) Then Exit Sub
    If Not SheetExists(gDash) Then
        MsgBox "There is no dashboard for '" & ws.Name & "' yet. Run BuildDashboard first.", vbInformation
        Exit Sub
    End If
    Set wsD = wb.Worksheets(gDash)

    p = ExportPath("pdf")
    If Len(p) = 0 Then Exit Sub

    wsD.ExportAsFixedFormat Type:=xlTypePDF, Filename:=p, Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=True
    Exit Sub

Fail:
    MsgBox "PDF export stopped: " & Err.Description, vbExclamation
End Sub

' saves the dashboard as one PNG picture
Public Sub ExportDashboardImage()
    Dim ws As Worksheet, lo As ListObject, wsD As Worksheet, prev As Worksheet
    Dim p As String, addr As String, rng As Range, co As ChartObject
    Dim z As Long, zoomed As Boolean, msg As String

    On Error GoTo Fail
    If Not ResolveTarget(ws, lo) Then Exit Sub
    If Not SheetExists(gDash) Then
        MsgBox "There is no dashboard for '" & ws.Name & "' yet. Run BuildDashboard first.", vbInformation
        Exit Sub
    End If
    Set wsD = wb.Worksheets(gDash)

    p = ExportPath("png")
    If Len(p) = 0 Then Exit Sub

    Set prev = ActiveSheet
    Application.ScreenUpdating = False
    wsD.Activate
    z = ActiveWindow.Zoom
    ActiveWindow.Zoom = 100
    zoomed = True

    addr = wsD.PageSetup.PrintArea
    If Len(addr) = 0 Then addr = wsD.UsedRange.Address
    Set rng = wsD.Range(addr)

    ' copy the dashboard as a picture, paste it into a temporary chart, save that chart as PNG
    rng.CopyPicture Appearance:=xlScreen, Format:=xlPicture
    Set co = wsD.ChartObjects.Add(rng.Left, rng.Top + rng.Height + 30, rng.width, rng.Height)
    co.Chart.ChartArea.Format.Line.Visible = msoFalse
    co.Activate
    co.Chart.Paste
    co.Chart.Export Filename:=p, FilterName:="PNG"
    co.Delete
    Set co = Nothing

    ActiveWindow.Zoom = z
    zoomed = False
    wsD.Range("A1").Select
    prev.Activate
    Application.ScreenUpdating = True
    MsgBox "Image saved:" & vbCrLf & p, vbInformation
    Exit Sub

Fail:
    msg = Err.Description
    On Error Resume Next
    If Not co Is Nothing Then co.Delete
    If zoomed Then ActiveWindow.Zoom = z
    Application.ScreenUpdating = True
    MsgBox "Image export stopped: " & msg & vbCrLf & "Try Export PDF instead.", vbExclamation
End Sub

' where to save an export: a Save dialog (default) or next to the workbook
Private Function ExportPath(ext As String) As String
    Dim base As String, folder As String, fn As Variant, filt As String

    base = SafeName(gDash) & "_" & Format(Now, "yyyymmdd_hhnn") & "." & ext
    folder = wb.Path
    If Len(folder) = 0 Or Left$(LCase$(folder), 4) = "http" Then folder = Environ("USERPROFILE") & "\Documents"

    If ASK_WHERE_TO_SAVE Then
        If ext = "pdf" Then
            filt = "PDF file (*.pdf),*.pdf"
        Else
            filt = "PNG image (*.png),*.png"
        End If
        fn = Application.GetSaveAsFilename(InitialFileName:=folder & "\" & base, FileFilter:=filt)
        If VarType(fn) = vbBoolean Then Exit Function          ' cancelled
        ExportPath = CStr(fn)
    Else
        ExportPath = folder & "\" & base
    End If
End Function

Private Function SafeName(s As String) As String
    Dim i As Long, ch As String, t As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If InStr("\/:*?""<>|", ch) > 0 Then t = t & "_" Else t = t & ch
    Next i
    SafeName = t
End Function

' =====================================================================
'  WHICH SHEET ARE WE WORKING ON
' =====================================================================
Private Function ResolveTarget(ByRef ws As Worksheet, ByRef lo As ListObject) As Boolean
    Dim nm As String

    Set wb = ActiveWorkbook
    If TypeName(ActiveSheet) <> "Worksheet" Then
        MsgBox "Click on a data sheet first, then run this again.", vbExclamation
        Exit Function
    End If
    Set ws = ActiveSheet

    ' run from a dashboard sheet -> work on its source data sheet
    nm = SourceTableOf(ws)
    If Len(nm) > 0 Then
        Set lo = FindTable(nm)
        If lo Is Nothing Then
            MsgBox "The data table for this dashboard could not be found.", vbExclamation
            Exit Function
        End If
        Set ws = lo.Parent
    ElseIf IsGeneratedSheet(ws.Name) Then
        MsgBox "Click on one of your data sheets first (not a Dash_, DQ_, Calc_ or Bkp_ sheet).", vbExclamation
        Exit Function
    End If

    SetContext ws
    Set lo = TableOn(ws, gTbl)
    ResolveTarget = True
End Function

Private Sub SetContext(ws As Worksheet)
    Dim i As Long, ch As String

    Set gSrc = ws
    gKey = ""
    For i = 1 To Len(ws.Name)
        ch = Mid$(ws.Name, i, 1)
        If ch Like "[A-Za-z0-9]" Then gKey = gKey & ch
    Next i
    If gKey = "" Then gKey = "S" & ws.Index
    gTbl = "tbl" & gKey
    gDash = "Dash_" & Left$(ws.Name, 26)
    gCalc = "Calc_" & Left$(ws.Name, 26)
    gBack = "Bkp_" & Left$(ws.Name, 27)
    gDQ = "DQ_" & Left$(ws.Name, 28)
End Sub

Private Function IsGeneratedSheet(n As String) As Boolean
    IsGeneratedSheet = (Left$(n, 5) = "Dash_" Or Left$(n, 5) = "Calc_" Or Left$(n, 4) = "Bkp_" _
                        Or Left$(n, 3) = "DQ_")
End Function

Private Function SourceTableOf(ws As Worksheet) As String
    On Error Resume Next
    SourceTableOf = Application.Evaluate(ws.Names("dash_src").RefersTo)
    If Err.Number <> 0 Then SourceTableOf = ""
    Err.Clear
End Function

Private Function FindTable(nm As String) As ListObject
    Dim s As Worksheet, lo As ListObject
    For Each s In wb.Worksheets
        For Each lo In s.ListObjects
            If lo.Name = nm Then
                Set FindTable = lo
                Exit Function
            End If
        Next lo
    Next s
End Function

Private Function TableOn(ws As Worksheet, nm As String) As ListObject
    Dim lo As ListObject
    For Each lo In ws.ListObjects
        If lo.Name = nm Then
            Set TableOn = lo
            Exit Function
        End If
    Next lo
End Function

Private Function SheetExists(sName As String) As Boolean
    Dim s As Worksheet
    On Error Resume Next
    Set s = wb.Worksheets(sName)
    On Error GoTo 0
    SheetExists = Not s Is Nothing
End Function

Private Function PivRef() As String
    PivRef = "'" & Replace(gCalc, "'", "''") & "'!"
End Function

' theme accent index: 5..10 = Accent 1..6 (same numbers for cells and charts)
Private Function AccentIdx() As Long
    Dim a As Long
    a = THEME_ACCENT
    If a < 1 Then a = 1
    If a > 6 Then a = 6
    AccentIdx = 4 + a
End Function

' a sheet name that says nothing about the data (Sheet1, Data, Table2...)
Private Function IsGenericName(n As String) As Boolean
    Dim s As String
    s = LCase$(Trim$(n))
    Do While Len(s) > 0
        If Right$(s, 1) Like "[0-9 ]" Then s = Left$(s, Len(s) - 1) Else Exit Do
    Loop
    IsGenericName = (InStr("|sheet|data|table|book|export|output|raw|raw data|dataset|data sheet|", "|" & s & "|") > 0) _
                    Or Len(s) = 0
End Function

' suggested title: the sheet name, or the workbook name when the sheet name is generic
Private Function DashTitle(ws As Worksheet) As String
    Dim n As String, i As Long
    n = ws.Name
    If IsGenericName(n) Then
        n = wb.Name
        i = InStrRev(n, ".")
        If i > 1 Then n = Left$(n, i - 1)
    End If
    DashTitle = UCase$(Trim$(Replace(Replace(n, "_", " "), "-", " ")))
End Function

' =====================================================================
'  BUILD: table + dashboard
' =====================================================================
Private Sub BuildNow(ws As Worksheet, lo As ListObject)
    Dim rng As Range, wsA As Worksheet, bk As Worksheet
    Dim nRows As Long, i As Long, msg As String, t As String, done As String

    If Not lo Is Nothing Then
        nRows = lo.ListRows.Count
    ElseIf ws.ListObjects.Count > 0 Then
        nRows = ws.ListObjects(1).ListRows.Count
    Else
        nRows = ActiveCell.CurrentRegion.Rows.Count - 1
    End If
    If nRows < 5 Then
        MsgBox "Need at least 5 rows of data on '" & ws.Name & "'. Click a cell inside your data and try again.", vbExclamation
        Exit Sub
    End If

    msg = "Build the dashboard '" & gDash & "' from sheet '" & ws.Name & "' (" & nRows & " rows)?" & vbCrLf & vbCrLf
    If SheetExists(gDash) Then msg = msg & "The existing dashboard will be replaced." & vbCrLf & vbCrLf
    msg = msg & "A backup copy of the sheet is made first (once), your data is converted to a table, " & _
          "a few helper columns (marked 'Auto') may be added to the right, and a data quality report sheet (" & _
          gDQ & ") is created."
    If MsgBox(msg, vbYesNo + vbQuestion, "Build dashboard") <> vbYes Then Exit Sub

    ' title of the dashboard
    gTitle = DashTitle(ws)
    If ASK_TITLE Then
        t = InputBox("Title for the dashboard:", "Dashboard title", gTitle)
        If Len(Trim$(t)) > 0 Then gTitle = UCase$(Trim$(t))
    End If

    Application.ScreenUpdating = False

    ' 1. backup of this data sheet (hidden)
    If Not SheetExists(gBack) Then
        ws.Copy After:=wb.Sheets(wb.Sheets.Count)
        Set bk = ActiveSheet
        bk.Name = gBack
        For i = bk.ListObjects.Count To 1 Step -1
            bk.ListObjects(i).Unlist
        Next i
        ws.Activate
        bk.Visible = xlSheetHidden
    End If

    ' 2. table
    If lo Is Nothing Then
        If ws.ListObjects.Count > 0 Then
            Set lo = ws.ListObjects(1)
        Else
            Set rng = ActiveCell.CurrentRegion
            If rng.Cells.Count < 4 Then Set rng = ws.UsedRange
            Set lo = ws.ListObjects.Add(xlSrcRange, rng, , xlYes)
            lo.TableStyle = "TableStyleMedium2"
            lo.Range.Columns.AutoFit
        End If
        lo.Name = gTbl
    End If

    ' 3. read the formats, plan the charts and the insight pivots
    FixTextDates lo
    PlanColumns lo
    AddHelpers lo
    Set gLo = lo
    PlanSpecs
    PlanInsightPivots
    Application.Calculate

    ' 4. pivots (hidden sheet), data quality report, dashboard, charts, slicers
    DeleteOldDashboard
    Set wsA = BuildPivots(lo)
    WriteQualityReport lo
    BuildDashboardSheet wsA, lo
    wsA.Visible = xlSheetHidden

    Application.ScreenUpdating = True
    done = "Dashboard '" & gDash & "' built from " & lo.ListRows.Count & " rows (" & gNSpec & " charts, " & _
           gNSl & " slicers, " & gIns & " insights)." & vbCrLf
    If Len(gFixedDates) > 0 Then
        done = done & "Dates stored as text were converted in: " & Left$(gFixedDates, Len(gFixedDates) - 2) & "." & vbCrLf
    End If
    done = done & "The data quality report is on sheet '" & gDQ & "'." & vbCrLf & _
           "Change the look any time from Page Layout > Themes." & vbCrLf & _
           "If the data changes later, run RefreshDashboard (or click Refresh on the dashboard)."
    MsgBox done, vbInformation
End Sub

' =====================================================================
'  REFRESH
' =====================================================================
Private Sub RefreshNow(lo As ListObject)
    Dim ws As Worksheet, wsC As Worksheet, pt As PivotTable, pc As PivotCache
    Dim lastRow As Long, lastCol As Long

    Set ws = lo.Parent
    Set wsC = wb.Worksheets(gCalc)
    Application.ScreenUpdating = False

    lastRow = ws.Cells(ws.Rows.Count, lo.Range.Column).End(xlUp).Row
    lastCol = lo.Range.Column + lo.Range.Columns.Count - 1
    If lastRow > lo.Range.Row Then
        lo.Resize ws.Range(ws.Cells(lo.Range.Row, lo.Range.Column), ws.Cells(lastRow, lastCol))
    End If
    Application.Calculate

    Set pc = wsC.PivotTables("pvtKPI").PivotCache
    pc.MissingItemsLimit = xlMissingItemsNone
    pc.Refresh

    ' keep the title that is already on the banner
    gTitle = Replace(CStr(wb.Worksheets(gDash).Cells(2, 2).Value), " - DASHBOARD", "")

    ' data quality report is rewritten from the current data
    WriteQualityReport lo

    On Error Resume Next
    For Each pt In wsC.PivotTables
        If Left$(pt.Name, 8) = "pvtChart" Then
            If pt.RowFields(1).AutoSortOrder = xlManual Then OrderNatural pt.RowFields(1)
        End If
    Next pt
    SetStamp wb.Worksheets(gDash)

    ' keep the helper sheets hidden
    wsC.Visible = xlSheetHidden
    If SheetExists(gBack) Then wb.Worksheets(gBack).Visible = xlSheetHidden
    On Error GoTo 0

    Application.ScreenUpdating = True
    MsgBox "Dashboard '" & gDash & "' refreshed. Rows: " & lo.ListRows.Count, vbInformation
End Sub

' =====================================================================
'  HELPERS: text utilities
' =====================================================================
Private Function Pad(h As String) As String
    Pad = " " & Replace(Replace(LCase$(h), "_", " "), "-", " ") & " "
End Function

Private Function HasAny(s As String, words As Variant) As Boolean
    Dim w As Variant
    For Each w In words
        If InStr(s, w) > 0 Then HasAny = True: Exit Function
    Next w
End Function

Private Function Pretty(h As String) As String
    Pretty = StrConv(Replace(Replace(h, "_", " "), "-", " "), vbProperCase)
End Function

Private Function StructRef(h As String) As String
    Dim t As String
    t = Replace(h, "'", "''")
    t = Replace(t, "[", "'[")
    t = Replace(t, "]", "']")
    t = Replace(t, "#", "'#")
    StructRef = t
End Function

Private Function IsHelper(h As String) As Boolean
    IsHelper = (h = MONTH_COL Or h = DAY_COL Or h = WEEK_COL Or h = YEAR_COL)
End Function

Private Function IsIdName(h As String) As Boolean
    IsIdName = HasAny(Pad(h), Array(" id ", " no ", " number ", " phone", " zip", " pin ", _
                " pincode", " postal", " code ", " mobile", " sku ")) _
               Or Right$(h, 2) = "ID" Or Right$(h, 2) = "Id"
End Function

' GPS coordinates: not amounts, and negative values are normal
Private Function IsCoordName(h As String) As Boolean
    IsCoordName = HasAny(Pad(h), Array(" latitude ", " longitude ", " lat ", " lon ", " lng "))
End Function

' look at a number format and say what kind of data it holds
Private Function FmtClass(nf As String) As String
    Dim s As String, clean As String, ch As String, i As Long
    Dim inQ As Boolean, inB As Boolean

    s = LCase$(nf)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch = """" Then
            inQ = Not inQ
        ElseIf ch = "[" Then
            inB = True
        ElseIf ch = "]" Then
            inB = False
        ElseIf Not inQ And Not inB Then
            clean = clean & ch
        End If
    Next i
    clean = Replace(Replace(clean, "am/pm", ""), "a/p", "")

    FmtClass = "OTHER"
    If InStr(s, "[h") > 0 Or InStr(s, "[m") > 0 Or InStr(s, "[s") > 0 Then
        FmtClass = "TIME"
    ElseIf InStr(clean, "d") > 0 Or InStr(clean, "y") > 0 Then
        FmtClass = "DATE"
    ElseIf InStr(clean, "h") > 0 Or InStr(clean, "s") > 0 Then
        FmtClass = "TIME"
    ElseIf InStr(clean, "%") > 0 Then
        FmtClass = "PCT"
    ElseIf InStr(s, "$") > 0 Or InStr(s, ChrW(8377)) > 0 Or InStr(s, ChrW(8364)) > 0 _
           Or InStr(s, ChrW(163)) > 0 Then
        FmtClass = "CUR"
    End If
End Function

Private Function MeasureScore(h As String, kind As String, ag As String) As Long
    Dim s As String: s = Pad(h)
    If HasAny(s, Array("amount", "sales", "revenue", "total", "profit", "income", _
                       "cost", "value", "spend", "salary", "turnover")) Then
        MeasureScore = 30
    ElseIf kind = "DUR" Then
        MeasureScore = 25
    ElseIf HasAny(s, Array("quantity", " qty ", "units", "volume", " count ")) Then
        MeasureScore = 20
    Else
        MeasureScore = 10
    End If
End Function

' the name shown on cards and in sentences; it must differ from the column name itself
' (a pivot data field cannot have the same name as a source column)
Private Function MeasCaption(h As String, ag As String) As String
    Dim p As String: p = Pretty(h)
    If ag = "Avg" Then
        If LCase$(Left$(p, 7)) = "average" Then
            MeasCaption = "Avg" & Mid$(p, 8)
        ElseIf LCase$(Left$(p, 4)) = "avg " Then
            MeasCaption = "Average " & Mid$(p, 5)
        Else
            MeasCaption = "Average " & p
        End If
    ElseIf LCase$(Left$(p, 5)) = "total" Then
        MeasCaption = p & " (Sum)"
    Else
        MeasCaption = "Total " & p
    End If
End Function

Private Sub MeasInfo(ByVal mi As Long, ByRef f As String, ByRef ag As String, _
                     ByRef cap As String, ByRef nf As String)
    If mi = 0 Then
        f = gHdr(1): ag = "Count": cap = "Record Count": nf = "#,##0"
    Else
        f = gHdr(mi): ag = gAgg(mi): cap = MeasCaption(f, ag): nf = gFmt(mi)
    End If
End Sub

Private Function AggConst(ag As String) As Long
    Select Case ag
        Case "Avg": AggConst = xlAverage
        Case "Count": AggConst = xlCount
        Case Else: AggConst = xlSum
    End Select
End Function

Private Function Meas(k As Long) As Long
    If k >= 1 And k <= gNMeas Then Meas = gMeas(k) Else Meas = 0
End Function

' the measure for the k-th chart when measures take turns
Private Function MeasTurn(k As Long) As Long
    If gNMeas = 0 Then
        MeasTurn = 0
    Else
        MeasTurn = gMeas(((k - 1) Mod gNMeas) + 1)
    End If
End Function

' =====================================================================
'  READ THE COLUMNS (types + number formats)
' =====================================================================
Private Sub ClassifyColumns(lo As ListObject)
    Dim i As Long, r As Long, nRows As Long, tot As Long, firstR As Long, ml As Long
    Dim v As Variant, data As Variant, d As Object, s As String
    Dim nNum As Long, nDate As Long, nText As Long, nNat As Long, nBig As Long, nFrac As Long
    Dim isInt As Boolean, fc As String, nf As String, rngC As Range
    Dim x As Double, mnV As Double, mxV As Double

    nRows = lo.ListRows.Count
    gCols = lo.ListColumns.Count
    ReDim gHdr(1 To gCols): ReDim gKind(1 To gCols): ReDim gAgg(1 To gCols)
    ReDim gFmt(1 To gCols): ReDim gDist(1 To gCols): ReDim gMaxLen(1 To gCols)
    ReDim gNumCat(1 To gCols): ReDim gNatural(1 To gCols): ReDim gHasFrac(1 To gCols)

    For i = 1 To gCols
        gHdr(i) = lo.ListColumns(i).Name
        gKind(i) = "SKIP": gAgg(i) = "Sum": gFmt(i) = "#,##0": gMaxLen(i) = 8
        If Not IsHelper(gHdr(i)) Then
            Set rngC = lo.ListColumns(i).DataBodyRange
            data = rngC.Value
            Set d = CreateObject("Scripting.Dictionary")
            nNum = 0: nDate = 0: nText = 0: nNat = 0: nBig = 0: nFrac = 0
            firstR = 0: isInt = True: ml = 0: mnV = 0: mxV = 0

            For r = 1 To nRows
                v = data(r, 1)
                If Not IsError(v) Then
                    If Not IsEmpty(v) Then
                        Select Case VarType(v)
                        Case vbString
                            s = Trim$(v)
                            If Len(s) > 0 Then
                                nText = nText + 1
                                If Len(s) > ml Then ml = Len(s)
                                If InStr(NATURAL_LIST, "|" & LCase$(s) & "|") > 0 Then nNat = nNat + 1
                                d(s) = 1
                                If firstR = 0 Then firstR = r
                            End If
                        Case vbDate
                            nDate = nDate + 1
                            If CDbl(v) >= 1 Then nBig = nBig + 1
                            If CDbl(v) <> Int(CDbl(v)) Then nFrac = nFrac + 1
                            d(CStr(CDbl(v))) = 1
                            If firstR = 0 Then firstR = r
                        Case vbBoolean
                            nText = nText + 1: d(CStr(v)) = 1
                            If firstR = 0 Then firstR = r
                        Case Else
                            nNum = nNum + 1: d(CStr(v)) = 1
                            If v <> Int(v) Then isInt = False
                            x = CDbl(v)
                            If nNum = 1 Then
                                mnV = x: mxV = x
                            Else
                                If x < mnV Then mnV = x
                                If x > mxV Then mxV = x
                            End If
                            If firstR = 0 Then firstR = r
                        End Select
                    End If
                End If
            Next r

            tot = nNum + nDate + nText
            gDist(i) = d.Count
            If ml > 0 Then gMaxLen(i) = ml
            If tot > 0 Then
                nf = rngC.Cells(firstR, 1).NumberFormat
                fc = FmtClass(nf)
                s = Pad(gHdr(i))

                If (nDate + nNum) >= 0.8 * tot And fc = "TIME" Then
                    ' duration (summed) or time of day (skipped)
                    If InStr(LCase$(nf), "[h") > 0 Or nBig > 0 Or _
                       HasAny(s, Array("duration", "hours", " hrs ", "idle", "elapsed", "worked", _
                                       "tracked", "spent", "total", "active", "break", "overtime")) Then
                        gKind(i) = "DUR": gAgg(i) = "Sum"
                        gFmt(i) = IIf(InStr(LCase$(nf), "ss") > 0, "[h]:mm:ss", "[h]:mm")
                    End If
                ElseIf nDate >= 0.8 * tot Then
                    gKind(i) = "DATE": gHasFrac(i) = (nFrac > 0)
                ElseIf nNum >= 0.8 * tot Then
                    If IsCoordName(gHdr(i)) Then
                        gKind(i) = "SKIP"                  ' coordinates are not amounts
                    ElseIf IsIdName(gHdr(i)) Then
                        gKind(i) = "ID"
                    ElseIf d.Count <= 30 And HasAny(s, Array(" year ", " month ", " quarter ", " week ", " day ")) Then
                        gKind(i) = "CAT": gNumCat(i) = True
                    ElseIf d.Count <= 12 And HasAny(s, Array(" rating ", " grade ", " class ", " rank ", _
                            " category ", " type ", " status ")) Then
                        gKind(i) = "CAT": gNumCat(i) = True
                    ElseIf isInt And d.Count <= 6 And tot >= 30 And fc <> "CUR" And fc <> "PCT" _
                           And Not HasAny(s, Array("amount", "sales", "revenue", "quantity", " qty ", "units", _
                                                   "profit", "cost", "price", "salary", "total")) Then
                        gKind(i) = "CAT": gNumCat(i) = True       ' small whole-number codes (1-5 ratings, 0-4 levels...)
                    ElseIf isInt And d.Count = tot And fc <> "CUR" And Not HasAny(s, Array("amount", "sales", _
                            "revenue", "quantity", "total", "price", "cost", "profit", "salary")) Then
                        gKind(i) = "ID"
                    Else
                        gKind(i) = "NUM"
                        ' averaged by name (whole words, so "operating" or "duration" do not match)
                        If fc = "PCT" Or HasAny(s, Array("price", "percent", "discount", "margin", "average", _
                                " avg ", " rating ", " ratings ", " score ", " scores ", " grade ", " grades ", _
                                " ratio ", " rate ", " age ", " pct ", " temp ", "temperature", "humidity", _
                                "utilization", "utilisation")) Then
                            gAgg(i) = "Avg"
                        End If
                        ' averaged by shape: values between 0 and 100 with many different values (marks, grades, scores)
                        If AUTO_AVG_SMALL_RANGE And gAgg(i) = "Sum" And fc <> "CUR" Then
                            If mnV >= 0 And mxV <= 100 And d.Count >= 15 And _
                               Not HasAny(s, Array("amount", "sales", "revenue", "quantity", " qty ", "units", _
                                                   "profit", "cost", "spend", "income", "salary", "total", _
                                                   "volume", " count ")) Then
                                gAgg(i) = "Avg"
                            End If
                        End If
                        If fc = "PCT" Then
                            gFmt(i) = "0.0%"
                        ElseIf gAgg(i) = "Avg" Or Not isInt Then
                            gFmt(i) = "#,##0.00"
                        Else
                            gFmt(i) = "#,##0"
                        End If
                    End If
                ElseIf nText >= 0.8 * tot Then
                    ' text that repeats: a category (names, departments, regions...)
                    If d.Count >= 2 And d.Count <= MAX_DISTINCT And d.Count <= tot * 0.5 Then
                        If IsIdName(gHdr(i)) And d.Count > 12 Then
                            gKind(i) = "ID"
                        Else
                            gKind(i) = "CAT"
                            If nNat >= 0.8 * nText Then gNatural(i) = True
                        End If
                    End If
                End If
            End If
        End If
    Next i
End Sub

Private Sub PlanColumns(lo As ListObject)
    Dim i As Long, k As Long, best As Long, pass As Long, q As Long, dupe As Boolean
    Dim used() As Boolean

    ClassifyColumns lo
    ReDim used(1 To gCols)
    gDate = 0: gNMeas = 0: gNCats = 0: gNSl = 0

    For i = 1 To gCols
        If gKind(i) = "DATE" And gDate = 0 Then gDate = i
    Next i

    ' up to 5 measures (numbers and durations), best keyword score first;
    ' equal scores: the column with more different values wins
    For k = 1 To 5
        best = 0
        For i = 1 To gCols
            If (gKind(i) = "NUM" Or gKind(i) = "DUR") And Not used(i) Then
                If best = 0 Then
                    best = i
                ElseIf MeasureScore(gHdr(i), gKind(i), gAgg(i)) > MeasureScore(gHdr(best), gKind(best), gAgg(best)) Then
                    best = i
                ElseIf MeasureScore(gHdr(i), gKind(i), gAgg(i)) = MeasureScore(gHdr(best), gKind(best), gAgg(best)) _
                       And gDist(i) > gDist(best) Then
                    best = i
                End If
            End If
        Next i
        If best > 0 Then
            gNMeas = gNMeas + 1: gMeas(gNMeas) = best: used(best) = True
        End If
    Next k

    ' up to 8 categories: short lists (12 or fewer values) first, then long lists
    ' (a long list whose size is within 10% of one already chosen is the same thing, e.g. Name / Employee ID)
    For pass = 1 To 2
        For i = 1 To gCols
            If gKind(i) = "CAT" And Not used(i) Then
                If (pass = 1 And gDist(i) <= 12) Or (pass = 2 And gDist(i) > 12) Then
                    dupe = False
                    If pass = 2 Then
                        For q = 1 To gNCats
                            If gDist(gCats(q)) > 12 Then
                                If Abs(gDist(gCats(q)) - gDist(i)) <= 0.1 * gDist(i) Then dupe = True
                            End If
                        Next q
                    End If
                    If Not dupe And gNCats < 8 Then
                        gNCats = gNCats + 1: gCats(gNCats) = i: used(i) = True
                    End If
                End If
            End If
        Next i
    Next pass

    ' up to 5 slicers: very short lists first, then medium, then long lists (names, departments...)
    For pass = 1 To 3
        For k = 1 To gNCats
            If gNSl < 5 Then
                If (pass = 1 And gDist(gCats(k)) <= 5) Or _
                   (pass = 2 And gDist(gCats(k)) > 5 And gDist(gCats(k)) <= 12) Or _
                   (pass = 3 And gDist(gCats(k)) > 12) Then
                    gNSl = gNSl + 1: gSl(gNSl) = gCats(k)
                End If
            End If
        Next k
    Next pass
End Sub

Private Sub AddCalcColumn(lo As ListObject, colName As String, f As String)
    Dim lc As ListColumn
    On Error Resume Next
    Set lc = lo.ListColumns(colName)
    On Error GoTo 0

    If lc Is Nothing Then Set lc = lo.ListColumns.Add
    lc.Name = colName
    lc.DataBodyRange.Formula = f
End Sub

Private Sub AddHelpers(lo As ListObject)
    Dim rngD As Range, ref As String, span As Double

    gGrain = "D": gTrendField = ""
    If gDate = 0 Then Exit Sub

    Set rngD = lo.ListColumns(gHdr(gDate)).DataBodyRange
    gMin = Application.WorksheetFunction.Min(rngD)
    gMax = Application.WorksheetFunction.Max(rngD)
    span = gMax - gMin
    ref = StructRef(gHdr(gDate))

    If span > 1100 Then
        gGrain = "Y"
        AddCalcColumn lo, YEAR_COL, "=IF(ISNUMBER([@[" & ref & "]]),TEXT([@[" & ref & "]],""yyyy""),"""")"
        gTrendField = YEAR_COL
    ElseIf span > 62 Then
        gGrain = "M"
        AddCalcColumn lo, MONTH_COL, "=IF(ISNUMBER([@[" & ref & "]]),TEXT([@[" & ref & "]],""yyyy-mm""),"""")"
        gTrendField = MONTH_COL
    ElseIf gHasFrac(gDate) Then
        AddCalcColumn lo, DAY_COL, "=IF(ISNUMBER([@[" & ref & "]]),INT([@[" & ref & "]]),"""")"
        lo.ListColumns(DAY_COL).DataBodyRange.NumberFormat = "dd-mmm-yyyy"
        gTrendField = DAY_COL
    Else
        gTrendField = gHdr(gDate)
    End If

    If span >= 14 Then
        AddCalcColumn lo, WEEK_COL, "=IF(ISNUMBER([@[" & ref & "]]),TEXT([@[" & ref & "]],""ddd""),"""")"
    End If
End Sub

' =====================================================================
'  TEXT DATES: a column where most values look like dates but are stored
'  as text is converted to real dates (the hidden Bkp_ sheet keeps the original)
' =====================================================================
Private Function SplitDate(ByVal s As String, ByRef p1 As Long, ByRef p2 As Long, _
                           ByRef p3 As Long, ByRef yearFirst As Boolean) As Boolean
    Dim parts() As String, i As Long, d As String

    s = Trim$(s)
    i = InStr(s, " "): If i > 0 Then s = Left$(s, i - 1)      ' drop a time part
    i = InStr(s, "T"): If i > 0 Then s = Left$(s, i - 1)      ' ISO 2012-07-31T10:15
    If InStr(s, "/") > 0 Then
        d = "/"
    ElseIf InStr(s, "-") > 0 Then
        d = "-"
    ElseIf InStr(s, ".") > 0 Then
        d = "."
    Else
        Exit Function
    End If
    parts = Split(s, d)
    If UBound(parts) <> 2 Then Exit Function
    For i = 0 To 2
        If Len(parts(i)) = 0 Or Len(parts(i)) > 4 Then Exit Function
        If Not parts(i) Like String(Len(parts(i)), "#") Then Exit Function
    Next i
    yearFirst = (Len(parts(0)) = 4)
    p1 = CLng(parts(0)): p2 = CLng(parts(1)): p3 = CLng(parts(2))
    SplitDate = True
End Function

Private Function ValidYMD(ByVal y As Long, ByVal m As Long, ByVal d As Long, ByRef dt As Double) As Boolean
    If y < 100 Then y = y + IIf(y < 50, 2000, 1900)
    If y < 1900 Or y > 2200 Or m < 1 Or m > 12 Or d < 1 Or d > 31 Then Exit Function
    If Day(DateSerial(y, m, d)) <> d Then Exit Function
    dt = CDbl(DateSerial(y, m, d))
    ValidYMD = True
End Function

Private Sub FixTextDates(lo As ListObject)
    Dim c As Long, r As Long, n As Long, nTxt As Long, nNum As Long, nMon As Long, nConv As Long
    Dim data As Variant, v As Variant, s As String, h As String, rng As Range
    Dim a As Long, b As Long, y As Long, yf As Boolean
    Dim bigA As Boolean, bigB As Boolean, dmy As Boolean, ok As Boolean, dt As Double
    Dim out() As Variant

    gFixedDates = ""
    If lo.DataBodyRange Is Nothing Then Exit Sub

    For c = 1 To lo.ListColumns.Count
        h = lo.ListColumns(c).Name
        If Not IsHelper(h) Then
            Set rng = lo.ListColumns(c).DataBodyRange
            data = rng.Value
            n = UBound(data, 1)
            nTxt = 0: nNum = 0: nMon = 0: bigA = False: bigB = False

            ' pass 1: how many text values look like dates, and which order (day-first or month-first)
            For r = 1 To n
                v = data(r, 1)
                If Not IsError(v) Then
                    If VarType(v) = vbString Then
                        s = Trim$(v)
                        If Len(s) > 0 Then
                            nTxt = nTxt + 1
                            If SplitDate(s, a, b, y, yf) Then
                                nNum = nNum + 1
                                If Not yf Then
                                    If a > 12 Then bigA = True
                                    If b > 12 Then bigB = True
                                End If
                            ElseIf Len(s) >= 8 And s Like "*[A-Za-z]*" And s Like "*#*" Then
                                If IsDate(s) Then nMon = nMon + 1       ' e.g. 31-Jul-2012
                            End If
                        End If
                    End If
                End If
            Next r

            If nTxt >= 5 And (nNum + nMon) >= 0.9 * nTxt Then
                If bigA Then
                    dmy = True
                ElseIf bigB Then
                    dmy = False
                Else
                    dmy = (Application.International(xlDateOrder) <> 0)
                End If

                ' pass 2: convert
                ReDim out(1 To n, 1 To 1)
                nConv = 0
                For r = 1 To n
                    v = data(r, 1)
                    out(r, 1) = v
                    If Not IsError(v) Then
                        If VarType(v) = vbString Then
                            s = Trim$(v)
                            If Len(s) > 0 Then
                                ok = False
                                If SplitDate(s, a, b, y, yf) Then
                                    If yf Then
                                        ok = ValidYMD(a, b, y, dt)
                                    ElseIf dmy Then
                                        ok = ValidYMD(y, b, a, dt)
                                    Else
                                        ok = ValidYMD(y, a, b, dt)
                                    End If
                                ElseIf Len(s) >= 8 And s Like "*[A-Za-z]*" Then
                                    If IsDate(s) Then
                                        dt = CDbl(CDate(s))
                                        ok = True
                                    End If
                                End If
                                If ok Then
                                    out(r, 1) = dt
                                    nConv = nConv + 1
                                End If
                            End If
                        End If
                    End If
                Next r

                If nConv >= 0.9 * nTxt Then
                    rng.NumberFormat = "dd-mmm-yyyy"       ' format first, then write the numbers
                    rng.Value = out
                    gFixedDates = gFixedDates & h & ", "
                End If
            End If
        End If
    Next c
End Sub

' =====================================================================
'  PLAN THE CHARTS (what each chart shows + which chart types suit it)
' =====================================================================
Private Sub AddSpec(kind As String, fld As String, mi As Long, elig As String, desc As Boolean, _
                    topN As Long, nat As Boolean, rowFmt As String, byText As String)
    Dim f As String, ag As String, cap As String, nf As String, q As Long, n As Long

    If gNSpec >= 16 Then Exit Sub
    For q = 1 To gNSpec
        If sField(q) = fld And sMeas(q) = mi Then Exit Sub      ' already planned
    Next q
    n = 0
    For q = 1 To gNSpec
        If sField(q) = fld Then n = n + 1
    Next q
    If n >= MAX_PER_FIELD Then Exit Sub

    MeasInfo mi, f, ag, cap, nf
    gNSpec = gNSpec + 1
    sKind(gNSpec) = kind: sField(gNSpec) = fld: sMeas(gNSpec) = mi
    sElig(gNSpec) = elig: sType(gNSpec) = CLng(Split(elig, ",")(0))
    sDesc(gNSpec) = desc: sTopN(gNSpec) = topN
    sNat(gNSpec) = nat: sFmt(gNSpec) = rowFmt: sNF(gNSpec) = nf
    sTitle(gNSpec) = cap & " by " & byText & IIf(topN > 0, " (Top 10)", "")
End Sub

' chart types that suit a time trend
Private Function TrendElig() As String
    Dim nPer As Double
    Select Case gGrain
        Case "Y": nPer = Year(CDate(gMax)) - Year(CDate(gMin)) + 1
        Case "M": nPer = DateDiff("m", CDate(gMin), CDate(gMax)) + 1
        Case Else: nPer = gMax - gMin + 1
    End Select
    If nPer <= 2 Then
        TrendElig = CStr(xlColumnClustered)
    ElseIf nPer > 24 Then
        TrendElig = xlLineMarkers & "," & xlArea
    Else
        TrendElig = xlLineMarkers & "," & xlArea & "," & xlColumnClustered
    End If
End Function

' chart types that suit values with a natural order (weekday, months, ratings...)
Private Function NaturalElig(n As Long) As String
    If n <= 2 Then
        NaturalElig = CStr(xlColumnClustered)
    Else
        NaturalElig = xlColumnClustered & "," & xlLineMarkers
    End If
End Function

Private Sub AddTrend(mi As Long)
    AddSpec "TREND", gTrendField, mi, TrendElig(), False, 0, False, _
            IIf(gGrain = "D" And Not gHasFrac(gDate), "dd-mmm", ""), _
            IIf(gGrain = "Y", "Year", IIf(gGrain = "M", "Month", "Day"))
End Sub

Private Sub AddWeekday(mi As Long)
    AddSpec "CAT", WEEK_COL, mi, CStr(xlColumnClustered), False, 0, True, "", "Weekday"
End Sub

Private Sub AddCatSpec(j As Long, mi As Long)
    Dim el As String, tn As Long, ag As String, f As String, cap As String, nf As String, n As Long

    MeasInfo mi, f, ag, cap, nf
    If ag = "Avg" Then
        If IsFlat(j, mi) Then Exit Sub
    End If
    tn = 0
    n = gDist(j)
    If gNatural(j) Or gNumCat(j) Then
        el = NaturalElig(n)
    ElseIf ag <> "Avg" And n <= 6 Then
        el = xlDoughnut & "," & xlPie & "," & xlColumnClustered & "," & xlBarClustered
    ElseIf n > 10 Then
        tn = 10
        el = xlBarClustered & "," & xlColumnClustered
    Else
        el = xlColumnClustered & "," & xlBarClustered
    End If
    AddSpec "CAT", gHdr(j), mi, el, (Not gNatural(j)) And (Not gNumCat(j)), tn, gNatural(j), "", Pretty(gHdr(j))
End Sub

' True when the average of measure column mi is almost the same for every value of category column j
Private Function IsFlat(j As Long, mi As Long) As Boolean
    Dim a As Variant, b As Variant, sums As Object, cnts As Object
    Dim r As Long, k As Variant, m As Double, mn As Double, mx As Double, first As Boolean

    If mi = 0 Or gLo Is Nothing Then Exit Function
    If gLo.DataBodyRange Is Nothing Then Exit Function

    a = gLo.ListColumns(j).DataBodyRange.Value
    b = gLo.ListColumns(mi).DataBodyRange.Value
    Set sums = CreateObject("Scripting.Dictionary")
    Set cnts = CreateObject("Scripting.Dictionary")

    For r = 1 To UBound(a, 1)
        If Not IsError(a(r, 1)) And Not IsError(b(r, 1)) Then
            If Not IsEmpty(a(r, 1)) And Not IsEmpty(b(r, 1)) Then
                If VarType(b(r, 1)) <> vbString And VarType(b(r, 1)) <> vbBoolean Then
                    k = CStr(a(r, 1))
                    sums(k) = sums(k) + CDbl(b(r, 1))
                    cnts(k) = cnts(k) + 1
                End If
            End If
        End If
    Next r

    If sums.Count < 2 Then Exit Function

    first = True
    For Each k In sums.Keys
        m = sums(k) / cnts(k)
        If first Then
            mn = m: mx = m: first = False
        Else
            If m < mn Then mn = m
            If m > mx Then mx = m
        End If
    Next k

    If (mx - mn) <= FLAT_PCT * IIf(Abs(mx) > Abs(mn), Abs(mx), Abs(mn)) Then IsFlat = True
End Function

' give each chart the suitable type that has been used the least so far
Private Sub AssignTypes()
    Dim used As Object, k As Long, i As Long, parts() As String
    Dim c As Long, u As Long, best As Long, bu As Long

    Set used = CreateObject("Scripting.Dictionary")
    For k = 1 To gNSpec
        parts = Split(sElig(k), ",")
        best = CLng(parts(0)): bu = 999
        For i = 0 To UBound(parts)
            c = CLng(parts(i))
            u = 0
            If used.Exists(CStr(c)) Then u = used(CStr(c))
            If u < bu Then
                bu = u: best = c
            End If
        Next i
        sType(k) = best
        used(CStr(best)) = bu + 1
    Next k
End Sub

Private Sub PlanSpecs()
    Dim k As Long, m As Long, c As Long, canWeek As Boolean

    gNSpec = 0
    canWeek = False
    If gDate > 0 Then canWeek = ((gMax - gMin) >= 14)

    ' 1. trend over time (main measure)
    If gDate > 0 Then AddTrend Meas(1)

    ' 2. one chart per category (measures take turns)
    For k = 1 To gNCats
        AddCatSpec gCats(k), MeasTurn(k)
    Next k

    ' 3. weekday pattern (main measure)
    If canWeek Then AddWeekday Meas(1)

    ' 4. second measure over time and by weekday
    If gNMeas >= 2 And gDate > 0 Then
        AddTrend Meas(2)
        If canWeek Then AddWeekday Meas(2)
    End If

    ' 5. the first two categories with every measure (more columns = more charts)
    For m = 1 To gNMeas
        For c = 1 To 2
            If c <= gNCats Then AddCatSpec gCats(c), Meas(m)
        Next c
    Next m

    ' 6. choose the chart types (as varied as possible)
    AssignTypes
End Sub

' =====================================================================
'  INSIGHT PIVOTS
'  A sentence like "X is the top ship mode" only makes sense when ALL ship modes
'  are compared. So each ranking reads from its own hidden pivot that follows every
'  slicer EXCEPT the one on its own field. The trend pivot ignores the timeline.
' =====================================================================
Private Function AddInsPivot(fld As String, mi As Long, kind As String) As Long
    If gNInsPv >= 4 Then
        AddInsPivot = 0
        Exit Function
    End If
    gNInsPv = gNInsPv + 1
    gInsPvF(gNInsPv) = fld
    gInsPvM(gNInsPv) = mi
    gInsPvKind(gNInsPv) = kind
    AddInsPivot = gNInsPv
End Function

Private Sub PlanInsightPivots()
    Dim k As Long, n As Long, t As Long, found As Long
    Dim f As String, ag As String, cap As String, nf As String, usedFld As String

    gNInsPv = 0: gPvTop1 = 0: gPvTop2 = 0: gPvConc = 0: gPvTrend = 0
    If gNSpec = 0 Then Exit Sub

    ' the first two ranked categories -> "who is on top" sentences
    For k = 1 To gNSpec
        If sKind(k) = "CAT" And sDesc(k) And n < 2 Then
            If InStr(usedFld, "|" & sField(k) & "|") = 0 Then
                t = AddInsPivot(sField(k), sMeas(k), "RANK")
                If n = 0 Then gPvTop1 = t Else gPvTop2 = t
                usedFld = usedFld & "|" & sField(k) & "|"
                n = n + 1
            End If
        End If
    Next k

    ' the first long list measured as a total -> "top 10 account for ..." sentence
    For k = 1 To gNSpec
        If gPvConc = 0 Then
            If sKind(k) = "CAT" And sTopN(k) > 0 Then
                MeasInfo sMeas(k), f, ag, cap, nf
                If ag <> "Avg" Then
                    found = 0
                    For t = 1 To gNInsPv
                        If gInsPvKind(t) = "RANK" And gInsPvF(t) = sField(k) And gInsPvM(t) = sMeas(k) Then found = t
                    Next t
                    If found = 0 Then found = AddInsPivot(sField(k), sMeas(k), "RANK")
                    gPvConc = found
                End If
            End If
        End If
    Next k

    ' the first trend -> peak period and latest-vs-previous sentences
    For k = 1 To gNSpec
        If gPvTrend = 0 Then
            If sKind(k) = "TREND" Then gPvTrend = AddInsPivot(sField(k), sMeas(k), "TREND")
        End If
    Next k
End Sub

Private Function MakeInsPivot(pc As PivotCache, ws As Worksheet, dest As Range, t As Long) As PivotTable
    Dim pt As PivotTable, f As String, ag As String, cap As String, nf As String

    MeasInfo gInsPvM(t), f, ag, cap, nf
    Set pt = pc.CreatePivotTable(TableDestination:=dest, TableName:="pvtIns" & t)

    With pt
        .ManualUpdate = True
        .PivotFields(gInsPvF(t)).Orientation = xlRowField
        .AddDataField .PivotFields(f), cap, AggConst(ag)
        .ManualUpdate = False

        .RowAxisLayout xlTabularRow
        .TableStyle2 = "PivotStyleMedium9"
        .HasAutoFormat = False
        .ColumnGrand = (gInsPvKind(t) = "RANK")     ' ranking pivots keep a grand total, trend pivots do not
        .DataFields(cap).NumberFormat = nf
    End With

    On Error Resume Next
    pt.PivotFields(gInsPvF(t)).PivotItems("(blank)").Visible = False
    If gInsPvKind(t) = "RANK" Then pt.PivotFields(gInsPvF(t)).AutoSort xlDescending, cap
    On Error GoTo 0

    Set MakeInsPivot = pt
End Function

' =====================================================================
'  SPARKLINE DATA FOR THE KPI CARDS
'  A hidden pivot (rows = periods; columns = record count + the card measures) feeds a
'  small block of formulas that always holds the LAST gSparkK periods. The sparklines
'  and the "up / down vs previous period" lines read from that block.
' =====================================================================
Private Sub BuildSparkBlock(wsA As Worksheet, pt As PivotTable)
    Dim n As Long, k As Long, i As Long, c As Long, nSer As Long
    Dim labRng As String, valRng As String, nRef As String, idxE As String
    Dim f As String, ag As String, cap As String, nf As String

    gSparkK = 0
    On Error Resume Next
    n = pt.DataBodyRange.Rows.Count
    On Error GoTo 0
    If n < 2 Then Exit Sub
    If n > 16 Then gSparkK = 16 Else gSparkK = n

    nSer = 1 + IIf(gNMeas > 3, 3, gNMeas)
    labRng = "$" & ColLtr(wsA, SP_COL) & "$4:$" & ColLtr(wsA, SP_COL) & "$3000"
    nRef = "$" & ColLtr(wsA, BLK_COL) & "$2"

    wsA.Cells(1, BLK_COL).Value = "Sparkline data (last " & gSparkK & " periods)"
    wsA.Cells(2, BLK_COL).Formula = "=COUNTA(" & labRng & ")"
    wsA.Cells(3, BLK_COL).Value = "Period"
    For k = 1 To nSer
        If k = 1 Then
            MeasInfo 0, f, ag, cap, nf
        Else
            MeasInfo gMeas(k - 1), f, ag, cap, nf
        End If
        wsA.Cells(3, BLK_COL + k).Value = cap
    Next k

    For i = 1 To gSparkK
        idxE = nRef & "+" & i & "-" & gSparkK
        wsA.Cells(3 + i, BLK_COL).Formula = "=IFERROR(IF(" & idxE & "<1,""""," & _
            PeriodLabel("INDEX(" & labRng & "," & idxE & ")") & "),"""")"
        For k = 1 To nSer
            c = BLK_COL + k
            valRng = "$" & ColLtr(wsA, SP_COL + k) & "$4:$" & ColLtr(wsA, SP_COL + k) & "$3000"
            wsA.Cells(3 + i, c).Formula = "=IFERROR(IF(" & idxE & "<1,0,INDEX(" & valRng & "," & idxE & ")),0)"
        Next k
    Next i
End Sub

' the sparkline source range of card number ser (1 = records, 2.. = measures)
Private Function sparkSrc(wsA As Worksheet, ser As Long) As String
    Dim L As String
    L = ColLtr(wsA, BLK_COL + ser)
    sparkSrc = PivRef() & "$" & L & "$4:$" & L & "$" & (3 + gSparkK)
End Function

' "up / down x% , latest period vs previous period" text for card number ser
Private Function ArrowFormula(wsA As Worksheet, ser As Long) As String
    Dim L As String, lastC As String, prevC As String, lastL As String, prevL As String

    L = ColLtr(wsA, BLK_COL + ser)
    lastC = PivRef() & "$" & L & "$" & (3 + gSparkK)
    prevC = PivRef() & "$" & L & "$" & (2 + gSparkK)
    L = ColLtr(wsA, BLK_COL)
    lastL = PivRef() & "$" & L & "$" & (3 + gSparkK)
    prevL = PivRef() & "$" & L & "$" & (2 + gSparkK)

    ArrowFormula = "=IFERROR(IF(" & prevC & "=0,"""",IF(" & lastC & ">=" & prevC & "," & _
        Lit(ChrW(9650) & " ") & "," & Lit(ChrW(9660) & " ") & ")&TEXT(ABS(" & lastC & "/" & prevC & "-1),""0.0%"")&" & _
        Lit("   ") & "&" & lastL & "&" & Lit(" vs ") & "&" & prevL & "),"""")"
End Function

' =====================================================================
'  KEY INSIGHTS: sentences written by formulas that read the pivots,
'  so they change when a slicer or the timeline is used
' =====================================================================
Private Function Lit(s As String) As String
    Lit = """" & Replace(s, """", """""") & """"
End Function

Private Function ColLtr(wsA As Worksheet, n As Long) As String
    ColLtr = Split(wsA.Cells(1, n).Address(True, False), "$")(0)
End Function

' the whole label column / value column of a chart pivot (rows 4 to 3000)
Private Function RngRef(wsA As Worksheet, k As Long, valCol As Boolean) As String
    Dim c As Long, L As String
    c = 7 + (k - 1) * 4
    If valCol Then c = c + 1
    L = ColLtr(wsA, c)
    RngRef = PivRef() & "$" & L & "$4:$" & L & "$3000"
End Function

' the same, for the insight pivots
Private Function InsCol(t As Long, valCol As Boolean) As Long
    InsCol = INS_COL + (t - 1) * 4
    If valCol Then InsCol = InsCol + 1
End Function

Private Function ICell(wsA As Worksheet, t As Long, valCol As Boolean, rw As Long) As String
    ICell = PivRef() & "$" & ColLtr(wsA, InsCol(t, valCol)) & "$" & rw
End Function

Private Function IRng(wsA As Worksheet, t As Long, valCol As Boolean) As String
    Dim L As String
    L = ColLtr(wsA, InsCol(t, valCol))
    IRng = PivRef() & "$" & L & "$4:$" & L & "$3000"
End Function

' grand total of an insight pivot
Private Function IGet(wsA As Worksheet, t As Long, cap As String) As String
    IGet = "GETPIVOTDATA(" & Lit(cap) & "," & PivRef() & "$" & ColLtr(wsA, InsCol(t, False)) & "$3)"
End Function

Private Function KpiGet(cap As String) As String
    KpiGet = "GETPIVOTDATA(" & Lit(cap) & "," & PivRef() & "$A$3)"
End Function

Private Function CapLow(cap As String) As String
    CapLow = LCase$(Replace(cap, " (Sum)", ""))
End Function

' dates in a daily trend are numbers and need formatting; year / month labels are already text
Private Function PeriodLabel(expr As String) As String
    If gGrain = "D" Then
        PeriodLabel = "TEXT(" & expr & ",""dd-mmm-yyyy"")"
    Else
        PeriodLabel = expr
    End If
End Function

Private Sub AddInsight(sentence As String)
    If gIns >= 6 Then Exit Sub
    gIns = gIns + 1
    gInsLine(gIns) = "=IFERROR(" & Lit(ChrW(8226) & "  ") & "&" & sentence & ","""")"
End Sub

Private Sub PlanInsights(wsA As Worksheet)
    Dim f As String, ag As String, cap As String, nf As String, nf2 As String
    Dim capL As String, fld As String, t As Long, i As Long, k As Long
    Dim lab4 As String, lab5 As String, val4 As String, val5 As String
    Dim labTop As String, valTop As String, labR As String, valR As String
    Dim s As String, hi As String, lw As String, nn As String, unit As String

    gIns = 0
    If gNSpec = 0 Then Exit Sub

    ' 1. who is on top (ranking over ALL values of the field; a "(blank)" group is skipped)
    For i = 1 To 2
        t = IIf(i = 1, gPvTop1, gPvTop2)
        If t > 0 Then
            MeasInfo gInsPvM(t), f, ag, cap, nf
            capL = CapLow(cap): fld = LCase$(Pretty(gInsPvF(t)))
            lab4 = ICell(wsA, t, False, 4): lab5 = ICell(wsA, t, False, 5)
            val4 = ICell(wsA, t, True, 4): val5 = ICell(wsA, t, True, 5)
            labTop = "IF(" & lab4 & "=""(blank)""," & lab5 & "," & lab4 & ")"
            valTop = "IF(" & lab4 & "=""(blank)""," & val5 & "," & val4 & ")"
            If ag = "Avg" Then
                s = labTop & "&" & Lit(" has the highest " & capL & ": ") & "&TEXT(" & valTop & "," & Lit(nf) & ")&" & Lit(".")
            Else
                s = labTop & "&" & Lit(" is the top " & fld & " by " & capL & ": ") & "&TEXT(" & valTop & "," & Lit(nf) & ")&" & _
                    Lit(" (") & "&TEXT(" & valTop & "/" & IGet(wsA, t, cap) & ",""0.0%"")&" & Lit(" of the total).")
            End If
            AddInsight s
        End If
    Next i

    ' 2. how concentrated the top 10 are (first 10 rows of the ranked pivot)
    If gPvConc > 0 Then
        t = gPvConc
        MeasInfo gInsPvM(t), f, ag, cap, nf
        capL = CapLow(cap): fld = LCase$(Pretty(gInsPvF(t)))
        valR = IRng(wsA, t, True)
        s = Lit("The top 10 values of " & fld & " account for ") & "&TEXT(SUM(INDEX(" & valR & ",1):INDEX(" & valR & _
            ",MIN(10,COUNT(" & valR & ")-1)))/" & IGet(wsA, t, cap) & ",""0.0%"")&" & Lit(" of " & capL & ".")
        AddInsight s
    End If

    ' 3. peak period (over all periods, so it ignores the timeline)
    If gPvTrend > 0 Then
        t = gPvTrend
        MeasInfo gInsPvM(t), f, ag, cap, nf
        capL = CapLow(cap)
        labR = IRng(wsA, t, False): valR = IRng(wsA, t, True)
        s = Lit("Peak " & capL & " was in ") & "&" & _
            PeriodLabel("INDEX(" & labR & ",MATCH(MAX(" & valR & ")," & valR & ",0))") & _
            "&" & Lit(" (") & "&TEXT(MAX(" & valR & ")," & Lit(nf) & ")&" & Lit(").")
        AddInsight s
    End If

    ' 4. best and weakest weekday (follows every filter, including the timeline)
    For k = 1 To gNSpec
        If sField(k) = WEEK_COL Then
            MeasInfo sMeas(k), f, ag, cap, nf
            capL = CapLow(cap)
            labR = RngRef(wsA, k, False): valR = RngRef(wsA, k, True)
            hi = "INDEX(" & labR & ",MATCH(MAX(" & valR & ")," & valR & ",0))"
            lw = "INDEX(" & labR & ",MATCH(MIN(" & valR & ")," & valR & ",0))"
            s = hi & "&" & Lit(" has the highest " & capL & " (") & "&TEXT(MAX(" & valR & ")," & Lit(nf) & ")&" & _
                Lit("), ") & "&" & lw & "&" & Lit(" the lowest (") & "&TEXT(MIN(" & valR & ")," & Lit(nf) & ")&" & Lit(").")
            AddInsight s
            Exit For
        End If
    Next k

    ' 5. latest period against the one before it
    If gPvTrend > 0 Then
        t = gPvTrend
        MeasInfo gInsPvM(t), f, ag, cap, nf
        labR = IRng(wsA, t, False): valR = IRng(wsA, t, True)
        unit = "day"
        If gGrain = "Y" Then unit = "year"
        If gGrain = "M" Then unit = "month"
        nn = "(COUNT(" & valR & ")-COUNTIF(" & labR & ",""(blank)""))"
        s = Lit("Latest " & unit & " (") & "&" & PeriodLabel("INDEX(" & labR & "," & nn & ")") & "&" & Lit(") is ") & _
            "&IF(INDEX(" & valR & "," & nn & ")>=INDEX(" & valR & "," & nn & "-1)," & Lit("up ") & "," & Lit("down ") & ")" & _
            "&TEXT(ABS(INDEX(" & valR & "," & nn & ")/INDEX(" & valR & "," & nn & "-1)-1),""0.0%"")&" & _
            Lit(" vs the previous one (") & "&" & PeriodLabel("INDEX(" & labR & "," & nn & "-1)") & "&" & Lit(").")
        s = "IF(" & nn & "<2,NA()," & s & ")"
        AddInsight s
    End If

    ' 6. average per record (main measure, only for totals)
    If gNMeas >= 1 Then
        If gAgg(gMeas(1)) = "Sum" Then
            MeasInfo gMeas(1), f, ag, cap, nf
            capL = CapLow(cap)
            nf2 = nf
            If nf = "#,##0" Then nf2 = "#,##0.00"
            s = Lit("Each record averages ") & "&TEXT(" & KpiGet(cap) & "/" & KpiGet("Record Count") & "," & Lit(nf2) & ")&" & Lit(" " & capL & ".")
            AddInsight s
        End If
    End If
End Sub

' =====================================================================
'  DATA QUALITY REPORT (its own sheet, rewritten on every build / refresh)
' =====================================================================
Private Sub WriteQualityReport(lo As ListObject)
    Dim ws As Worksheet, prevWs As Worksheet
    Dim data As Variant, nR As Long, nCol As Long, c As Long, r As Long, idx As Long
    Dim hdr As String, v As Variant, s As String, nf As String, fc As String, isTime As Boolean
    Dim d As Object, dn As Object, keyD As Object, skipCol() As Boolean
    Dim nBlank As Long, nErr As Long, nNum As Long, nDate As Long, nText As Long, firstR As Long
    Dim nNeg As Long, nZero As Long, nOut As Long, nSpace As Long, nFut As Long, nOld As Long
    Dim mn As Double, mx As Double, mean As Double, m2 As Double, delta As Double, x As Double, sd As Double
    Dim dMn As Double, dMx As Double
    Dim tot As Long, mainN As Long, typ As String, iss As String, outFmt As String
    Dim rowOut As Long, nIssue As Long, filled As Double, allCells As Double
    Dim dupRows As Long, key As String, spanY As Double
    Dim isNumLike As Boolean, isDt As Boolean, limitFuture As Double, lastRow As Long
    Dim hdrs As Variant, edge As Variant

    If lo.DataBodyRange Is Nothing Then Exit Sub
    Set prevWs = ActiveSheet
    data = lo.DataBodyRange.Value
    If Not IsArray(data) Then Exit Sub
    nR = UBound(data, 1): nCol = UBound(data, 2)
    limitFuture = CDbl(Date) + 366

    ReDim skipCol(1 To nCol)
    For c = 1 To nCol
        skipCol(c) = IsHelper(lo.ListColumns(c).Name)
    Next c

    ' the sheet (created once, cleared and rewritten afterwards)
    If SheetExists(gDQ) Then
        Set ws = wb.Worksheets(gDQ)
        ws.Cells.UnMerge
        ws.Cells.Clear
    Else
        Set ws = wb.Worksheets.Add(After:=lo.Parent)
        ws.Name = gDQ
    End If

    ' exact duplicate rows
    Set keyD = CreateObject("Scripting.Dictionary")
    For r = 1 To nR
        key = ""
        For c = 1 To nCol
            If Not skipCol(c) Then
                If IsError(data(r, c)) Then
                    key = key & "#ERR" & Chr(30)
                Else
                    key = key & CStr(data(r, c)) & Chr(30)
                End If
            End If
        Next c
        If keyD.Exists(key) Then
            dupRows = dupRows + 1
        Else
            keyD(key) = 1
        End If
    Next r

    ' one row per column
    hdrs = Array("Column", "Type", "Filled", "Blank", "Blank %", "Distinct", "Min", "Max", "Issues")
    For c = 0 To 8
        ws.Cells(11, 2 + c).Value = hdrs(c)
    Next c

    idx = 0
    For c = 1 To nCol
        If Not skipCol(c) Then
            idx = idx + 1
            rowOut = 11 + idx
            hdr = lo.ListColumns(c).Name

            ' number format of the first filled cell tells dates from durations
            firstR = 0
            For r = 1 To nR
                If Not IsError(data(r, c)) Then
                    If Not IsEmpty(data(r, c)) Then
                        If VarType(data(r, c)) <> vbString Then
                            firstR = r: Exit For
                        ElseIf Len(Trim$(data(r, c))) > 0 Then
                            firstR = r: Exit For
                        End If
                    End If
                End If
            Next r
            nf = "General"
            If firstR > 0 Then nf = lo.ListColumns(c).DataBodyRange.Cells(firstR, 1).NumberFormat
            fc = FmtClass(nf)
            isTime = (fc = "TIME")

            Set d = CreateObject("Scripting.Dictionary")
            Set dn = CreateObject("Scripting.Dictionary")
            nBlank = 0: nErr = 0: nNum = 0: nDate = 0: nText = 0
            nNeg = 0: nZero = 0: nOut = 0: nSpace = 0: nFut = 0: nOld = 0
            mn = 0: mx = 0: mean = 0: m2 = 0: dMn = 0: dMx = 0

            For r = 1 To nR
                v = data(r, c)
                If IsError(v) Then
                    nErr = nErr + 1
                ElseIf IsEmpty(v) Then
                    nBlank = nBlank + 1
                Else
                    isNumLike = False: isDt = False
                    Select Case VarType(v)
                    Case vbString
                        s = v
                        If Len(Trim$(s)) = 0 Then
                            nBlank = nBlank + 1
                        Else
                            nText = nText + 1
                            d(s) = 1
                            dn(LCase$(Trim$(s))) = 1
                            If s <> Trim$(s) Then nSpace = nSpace + 1
                        End If
                    Case vbBoolean
                        nText = nText + 1
                        d(CStr(v)) = 1: dn(CStr(v)) = 1
                    Case vbDate
                        x = CDbl(v)
                        If isTime Then isNumLike = True Else isDt = True
                    Case Else
                        x = CDbl(v)
                        isNumLike = True
                    End Select

                    If isNumLike Then
                        nNum = nNum + 1
                        d(CStr(x)) = 1
                        If x < 0 Then nNeg = nNeg + 1
                        If x = 0 Then nZero = nZero + 1
                        If nNum = 1 Then
                            mn = x: mx = x
                        Else
                            If x < mn Then mn = x
                            If x > mx Then mx = x
                        End If
                        delta = x - mean
                        mean = mean + delta / nNum
                        m2 = m2 + delta * (x - mean)
                    ElseIf isDt Then
                        nDate = nDate + 1
                        d(CStr(x)) = 1
                        If nDate = 1 Then
                            dMn = x: dMx = x
                        Else
                            If x < dMn Then dMn = x
                            If x > dMx Then dMx = x
                        End If
                        If x > limitFuture Then nFut = nFut + 1
                        If x < CDbl(DateSerial(1990, 1, 1)) Then nOld = nOld + 1
                    End If
                End If
            Next r

            tot = nNum + nDate + nText
            filled = filled + tot
            allCells = allCells + nR

            ' type
            typ = "Empty": mainN = 0
            If tot > 0 Then
                mainN = nNum: typ = "Number"
                If nDate > mainN Then mainN = nDate: typ = "Date"
                If nText > mainN Then mainN = nText: typ = "Text"
                If typ = "Number" Then
                    If isTime Then
                        typ = "Duration"
                    ElseIf fc = "PCT" Then
                        typ = "Percent"
                    End If
                End If
            End If

            ' issues, in plain words
            iss = ""
            If nBlank > 0 Then iss = iss & Format(nBlank, "#,##0") & " blank cell(s) (" & Format(nBlank / nR, "0.0%") & "); "
            If nErr > 0 Then iss = iss & nErr & " error cell(s); "
            If tot > 0 Then
                If tot - mainN > 0 Then iss = iss & (tot - mainN) & " value(s) of a different type than the rest (" & LCase$(typ) & "); "
            End If
            If nDate > 0 Then
                If nFut > 0 Then iss = iss & Format(nFut, "#,##0") & " date(s) more than a year in the future (latest " & Format(dMx, "dd-mmm-yyyy") & "); "
                If nOld > 0 Then iss = iss & nOld & " date(s) before 1990; "
                spanY = (dMx - dMn) / 365.25
                If spanY > 10 Then iss = iss & "dates span about " & Format(spanY, "0") & " years; "
            End If
            If nNum > 0 Then
                ' negative values are normal for coordinates, so they are not reported there
                If nNeg > 0 And Not IsCoordName(hdr) Then iss = iss & Format(nNeg, "#,##0") & " negative value(s); "
                If nNum >= 30 Then
                    sd = Sqr(m2 / nNum)
                    If sd > 0 Then
                        For r = 1 To nR
                            v = data(r, c)
                            If Not IsError(v) Then
                                If Not IsEmpty(v) Then
                                    If VarType(v) <> vbString And VarType(v) <> vbBoolean Then
                                        If VarType(v) <> vbDate Or isTime Then
                                            If Abs(CDbl(v) - mean) > 4 * sd Then nOut = nOut + 1
                                        End If
                                    End If
                                End If
                            End If
                        Next r
                        If nOut > 0 Then iss = iss & nOut & " extreme value(s) (more than 4 standard deviations from the average); "
                    End If
                End If
                ' a 0/1 flag column is expected to contain many zeros, so it is not reported
                If d.Count > 2 Then
                    If nZero / nNum > 0.3 Then iss = iss & Format(nZero / nNum, "0%") & " of the values are zero; "
                End If
            End If
            If nText > 0 Then
                If nSpace > 0 Then iss = iss & nSpace & " value(s) with extra spaces at the start or end; "
                If d.Count > dn.Count Then iss = iss & (d.Count - dn.Count) & " spelling variant(s) that differ only by case or spaces; "
            End If
            If d.Count = 1 And tot > 1 Then iss = iss & "the same value in every row (no variation); "

            If Len(iss) > 0 Then
                iss = Left$(iss, Len(iss) - 2)
                nIssue = nIssue + 1
            Else
                iss = "OK"
            End If

            ' write the row
            ws.Cells(rowOut, 2).Value = hdr
            ws.Cells(rowOut, 3).Value = typ
            ws.Cells(rowOut, 4).Value = tot
            ws.Cells(rowOut, 5).Value = nBlank
            ws.Cells(rowOut, 6).Value = nBlank / nR
            ws.Cells(rowOut, 7).Value = d.Count
            If typ = "Number" Or typ = "Percent" Or typ = "Duration" Then
                If typ = "Duration" Then
                    outFmt = "[h]:mm:ss"
                ElseIf typ = "Percent" Then
                    outFmt = "0.00%"
                Else
                    outFmt = "#,##0.00"
                End If
                ws.Cells(rowOut, 8).Value = mn
                ws.Cells(rowOut, 9).Value = mx
                ws.Cells(rowOut, 8).NumberFormat = outFmt
                ws.Cells(rowOut, 9).NumberFormat = outFmt
            ElseIf typ = "Date" Then
                ws.Cells(rowOut, 8).Value = dMn
                ws.Cells(rowOut, 9).Value = dMx
                ws.Cells(rowOut, 8).NumberFormat = "dd-mmm-yyyy"
                ws.Cells(rowOut, 9).NumberFormat = "dd-mmm-yyyy"
            End If
            ws.Cells(rowOut, 10).Value = iss
            If iss = "OK" Then
                ws.Cells(rowOut, 10).Font.Color = RGB(0, 97, 0)
            Else
                ws.Cells(rowOut, 10).Interior.Color = RGB(255, 199, 206)
                ws.Cells(rowOut, 10).Font.Color = RGB(156, 0, 6)
            End If
        End If
    Next c
    lastRow = 11 + idx

    ' summary
    ws.Cells(5, 2).Value = "Rows analysed":                 ws.Cells(5, 3).Value = nR
    ws.Cells(6, 2).Value = "Columns analysed":              ws.Cells(6, 3).Value = idx
    ws.Cells(7, 2).Value = "Completeness (cells filled)"
    If allCells > 0 Then ws.Cells(7, 3).Value = filled / allCells
    ws.Cells(8, 2).Value = "Exact duplicate rows":          ws.Cells(8, 3).Value = dupRows
    ws.Cells(8, 4).Value = Format(dupRows / nR, "0.0%") & " of the rows"
    ws.Cells(9, 2).Value = "Columns with issues":           ws.Cells(9, 3).Value = nIssue

    ' look (colours follow the theme)
    On Error Resume Next
    ws.Tab.ThemeColor = AccentIdx()
    ws.Columns("A").ColumnWidth = 2
    ws.Columns("B").ColumnWidth = 30
    ws.Columns("C").ColumnWidth = 14
    ws.Columns("D:G").ColumnWidth = 11
    ws.Columns("H:I").ColumnWidth = 17
    ws.Columns("J").ColumnWidth = 95

    With ws.Range("B2:J3")
        .Merge
        .Value = "DATA QUALITY REPORT  -  " & gTitle
        .Font.ThemeFont = xlThemeFontMajor
        .Font.Size = 20
        .Font.Bold = True
        .Font.ThemeColor = xlThemeColorDark1
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
        .Interior.ThemeColor = AccentIdx()
        .Interior.TintAndShade = -0.25
    End With
    ws.Range("B4").Value = "Created " & Format(Now, "dd-mmm-yyyy hh:mm") & " from table '" & lo.Name & _
                           "'. Dates, durations and percentages are recognised from the cell formats."
    ws.Range("B4").Font.Italic = True
    ws.Range("B4").Font.ThemeColor = xlThemeColorLight1
    ws.Range("B4").Font.TintAndShade = 0.4

    With ws.Range("B5:B9")
        .Font.Bold = True
    End With
    With ws.Range("C5:C9")
        .HorizontalAlignment = xlLeft
        .Font.Bold = True
        .Font.Size = 12
        .Font.ThemeColor = AccentIdx()
        .Font.TintAndShade = -0.25
    End With
    ws.Range("C5:C6").NumberFormat = "#,##0"
    ws.Range("C7").NumberFormat = "0.0%"
    ws.Range("C8:C9").NumberFormat = "#,##0"
    If dupRows > 0 Then ws.Range("C8").Font.Color = RGB(156, 0, 6)
    If nIssue > 0 Then ws.Range("C9").Font.Color = RGB(156, 0, 6)

    With ws.Range("B11:J11")
        .Font.Bold = True
        .Font.ThemeColor = xlThemeColorDark1
        .Interior.ThemeColor = AccentIdx()
        .Interior.TintAndShade = -0.25
        .VerticalAlignment = xlCenter
    End With
    If lastRow >= 12 Then
        ws.Range(ws.Cells(12, 4), ws.Cells(lastRow, 5)).NumberFormat = "#,##0"
        ws.Range(ws.Cells(12, 6), ws.Cells(lastRow, 6)).NumberFormat = "0.0%"
        ws.Range(ws.Cells(12, 7), ws.Cells(lastRow, 7)).NumberFormat = "#,##0"
        ws.Range(ws.Cells(12, 8), ws.Cells(lastRow, 9)).HorizontalAlignment = xlRight
        ws.Range(ws.Cells(12, 10), ws.Cells(lastRow, 10)).WrapText = True
        ws.Range(ws.Cells(12, 2), ws.Cells(lastRow, 10)).VerticalAlignment = xlTop
        For Each edge In Array(xlEdgeBottom, xlInsideHorizontal)
            With ws.Range(ws.Cells(12, 2), ws.Cells(lastRow, 10)).Borders(edge)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .ThemeColor = xlThemeColorDark1
                .TintAndShade = -0.15
            End With
        Next edge
        ws.Rows("12:" & lastRow).AutoFit
    End If

    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ws.Range("A1").Select
    prevWs.Activate
    On Error GoTo 0
End Sub

' =====================================================================
'  CLEANING UP OLD OUTPUT OF THIS SHEET ONLY
' =====================================================================
Private Sub DeleteOldDashboard()
    Dim i As Long, nm As String, pre As String

    pre = "slc_" & gKey & "_"
    Application.DisplayAlerts = False
    On Error Resume Next
    For i = wb.SlicerCaches.Count To 1 Step -1
        nm = wb.SlicerCaches(i).Name
        If Left$(nm, Len(pre)) = pre Or nm = "tl_" & gKey Then wb.SlicerCaches(i).Delete
    Next i
    wb.Worksheets(gDash).Delete
    wb.Worksheets(gCalc).Delete
    wb.Worksheets(gDQ).Delete
    On Error GoTo 0
    Application.DisplayAlerts = True
End Sub

Private Sub OrderNatural(pf As PivotField)
    Dim lists As Variant, L As Variant, nm As Variant
    Dim it As PivotItem, it2 As PivotItem, found As Boolean, pos As Long

    lists = Array("Morning,Afternoon,Evening,Night,Midnight", _
        "Monday,Tuesday,Wednesday,Thursday,Friday,Saturday,Sunday", _
        "Mon,Tue,Wed,Thu,Fri,Sat,Sun", _
        "January,February,March,April,May,June,July,August,September,October,November,December", _
        "Jan,Feb,Mar,Apr,May,Jun,Jul,Aug,Sep,Oct,Nov,Dec")
    On Error Resume Next
    For Each L In lists
        found = False
        For Each it In pf.PivotItems
            If InStr(1, "," & L & ",", "," & it.Name & ",", vbTextCompare) > 0 Then
                found = True: Exit For
            End If
        Next it
        If found Then
            pos = 0
            For Each nm In Split(L, ",")
                Set it2 = Nothing
                Set it2 = pf.PivotItems(nm)
                If Not it2 Is Nothing Then
                    pos = pos + 1
                    it2.Position = pos
                End If
            Next nm
            Exit For
        End If
    Next L
End Sub

' =====================================================================
'  PIVOTS
' =====================================================================
Private Function BuildPivots(lo As ListObject) As Worksheet
    Dim wsA As Worksheet, pc As PivotCache, pt As PivotTable
    Dim k As Long, col As Long, f As String, ag As String, cap As String, nf As String

    Set wsA = wb.Worksheets.Add(After:=lo.Parent)
    wsA.Name = gCalc
    ActiveWindow.DisplayGridlines = False

    Set pc = wb.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=gTbl)

    ' KPI pivot: record count + every measure (feeds the cards and the insight sentences)
    wsA.Range("A1").Value = "KPI Totals"
    Set pt = pc.CreatePivotTable(TableDestination:=wsA.Range("A3"), TableName:="pvtKPI")
    pt.ManualUpdate = True
    MeasInfo 0, f, ag, cap, nf
    pt.AddDataField pt.PivotFields(f), cap, xlCount
    For k = 1 To gNMeas
        MeasInfo gMeas(k), f, ag, cap, nf
        pt.AddDataField pt.PivotFields(f), cap, AggConst(ag)
    Next k
    pt.ManualUpdate = False
    pt.TableStyle2 = "PivotStyleMedium9"
    pt.HasAutoFormat = False

    ' one pivot per chart
    For k = 1 To gNSpec
        col = 7 + (k - 1) * 4
        wsA.Cells(1, col).Value = sTitle(k)
        Set pt = MakePivot(pc, wsA, wsA.Cells(3, col), "pvtChart" & k, k)
        sPivot(k) = pt.Name
        If sNat(k) Then OrderNatural pt.PivotFields(sField(k))
    Next k

    ' the insight pivots (rankings and trend for the sentences)
    For k = 1 To gNInsPv
        col = INS_COL + (k - 1) * 4
        wsA.Cells(1, col).Value = IIf(gInsPvKind(k) = "TREND", "Insight: trend", "Insight: ranking") & " - " & gInsPvF(k)
        Set pt = MakeInsPivot(pc, wsA, wsA.Cells(3, col), k)
    Next k

    ' the sparkline pivot: record count + the card measures, one row per period
    gSparkK = 0
    If gDate > 0 And Len(gTrendField) > 0 Then
        wsA.Cells(1, SP_COL).Value = "Sparkline pivot (ignores the timeline)"
        Set pt = pc.CreatePivotTable(TableDestination:=wsA.Cells(3, SP_COL), TableName:="pvtSpark")
        With pt
            .ManualUpdate = True
            .PivotFields(gTrendField).Orientation = xlRowField
            MeasInfo 0, f, ag, cap, nf
            .AddDataField .PivotFields(f), cap, xlCount
            For k = 1 To IIf(gNMeas > 3, 3, gNMeas)
                MeasInfo gMeas(k), f, ag, cap, nf
                .AddDataField .PivotFields(f), cap, AggConst(ag)
            Next k
            .ManualUpdate = False
            .RowAxisLayout xlTabularRow
            .TableStyle2 = "PivotStyleMedium9"
            .HasAutoFormat = False
            .ColumnGrand = False
        End With
        On Error Resume Next
        pt.PivotFields(gTrendField).PivotItems("(blank)").Visible = False
        On Error GoTo 0
        BuildSparkBlock wsA, pt
    End If

    With wsA.Range("A1:CZ1")
        .Font.Bold = True
        .Font.Size = 12
        .Font.ThemeColor = AccentIdx()
        .Font.TintAndShade = -0.25
    End With
    wsA.Columns("A:CZ").AutoFit

    Set BuildPivots = wsA
End Function

Private Function MakePivot(pc As PivotCache, ws As Worksheet, dest As Range, _
                           pvtName As String, k As Long) As PivotTable
    Dim pt As PivotTable, f As String, ag As String, cap As String, nf As String

    MeasInfo sMeas(k), f, ag, cap, nf
    Set pt = pc.CreatePivotTable(TableDestination:=dest, TableName:=pvtName)

    With pt
        .ManualUpdate = True
        .PivotFields(sField(k)).Orientation = xlRowField
        .AddDataField .PivotFields(f), cap, AggConst(ag)
        .ManualUpdate = False

        .RowAxisLayout xlTabularRow
        .TableStyle2 = "PivotStyleMedium9"
        .HasAutoFormat = False
        .ColumnGrand = False
        .DataFields(cap).NumberFormat = sNF(k)
    End With

    On Error Resume Next
    If sFmt(k) <> "" Then pt.PivotFields(sField(k)).NumberFormat = sFmt(k)
    If sDesc(k) Then pt.PivotFields(sField(k)).AutoSort xlDescending, cap
    If sTopN(k) > 0 Then
        pt.PivotFields(sField(k)).PivotFilters.Add2 Type:=xlTopCount, _
            DataField:=pt.DataFields(1), Value1:=sTopN(k)
    End If
    On Error GoTo 0

    Set MakePivot = pt
End Function

' =====================================================================
'  DASHBOARD GRID
'  The dashboard sheet uses many narrow equal columns (gN of them: 120 or 180).
'  120 and 180 divide evenly by 1-6, so 1-5 KPI cards, up to 5 slicers and
'  1-4 charts per row always come out exactly the same width, edge to edge.
'  Rows: toolbar 1, banner 2-4, cards 6-10, gap 11, insights from gB0 (12),
'        slicer strip (gStrip), charts (gTop..)
' =====================================================================
Private Sub PlanLayout()
    Dim n As Long, shift As Long

    n = gNSpec
    If n <= 4 Then
        gPerRow = 2
    ElseIf n <= 9 Then
        gPerRow = 3
    Else
        gPerRow = 4
    End If

    If n <= 0 Then
        gr = 0
    Else
        gr = -Int(-n / gPerRow)               ' rounded up
    End If

    If gPerRow = 4 Then gN = 180 Else gN = 120

    If gr <= 1 Then
        gChartH = 31
    ElseIf gPerRow = 4 Then
        gChartH = 16
    Else
        gChartH = 15
    End If

    ' cards use rows 6-10, row 11 is a gap, so everything below starts at row 12
    gB0 = 12

    ' the insights panel (header + sentences + a gap) pushes the rest down
    If gIns > 0 Then shift = gIns + 2 Else shift = 0
    gStrip = gB0 + shift
    gTop = gB0 + 9 + shift

    If gr = 0 Then
        gLastRow = gTop - 1
    Else
        gLastRow = gTop + gr * (gChartH + 1) - 2
    End If
End Sub

' which cells chart number idx occupies; rows are balanced (e.g. 14 charts = 4+4+3+3)
' and every row spans the full width, so the right-hand edge always lines up
Private Function ChartRange(ws As Worksheet, idx As Long, n As Long, _
                            ByRef isFirst As Boolean, ByRef isLast As Boolean) As Range
    Dim base As Long, extra As Long
    Dim i As Long, startIdx As Long, cnt As Long, pos As Long, rowNo As Long
    Dim r1 As Long, r2 As Long, w As Long, c1 As Long, c2 As Long

    base = n \ gr
    extra = n Mod gr
    startIdx = 1
    For i = 1 To gr
        cnt = base + IIf(i <= extra, 1, 0)
        If idx < startIdx + cnt Then
            rowNo = i
            pos = idx - startIdx + 1
            Exit For
        End If
        startIdx = startIdx + cnt
    Next i

    r1 = gTop + (rowNo - 1) * (gChartH + 1)
    r2 = r1 + gChartH - 1

    w = gN \ cnt
    c1 = 2 + (pos - 1) * w
    If pos = cnt Then
        c2 = gN + 1
    Else
        c2 = c1 + w - 1
    End If
    isFirst = (pos = 1)
    isLast = (pos = cnt)
    Set ChartRange = ws.Range(ws.Cells(r1, c1), ws.Cells(r2, c2))
End Function

' =====================================================================
'  DASHBOARD SHEET - every colour is linked to the theme
'  NOTE: in Excel's naming, xlThemeColorDark1 = WHITE (Background 1)
'        and xlThemeColorLight1 = BLACK (Text 1).
' =====================================================================
Private Sub BuildDashboardSheet(wsA As Worksheet, lo As ListObject)
    Dim ws As Worksheet, shp As Shape, k As Long, i As Long, t As Long
    Dim lbl(1 To 5) As String, frm(1 To 5) As String, fm(1 To 5) As String, fs(1 To 5) As Long
    Dim subF(1 To 5) As String, spkSrc(1 To 5) As String
    Dim nC As Long, f As String, ag As String, cap As String, nf As String
    Dim lab4 As String, lab5 As String, val4 As String, val5 As String, valTop As String
    Dim w As Long, c1 As Long, c2 As Long
    Dim pvts As Variant, pvtNames As String
    Dim avail As Long, tlCols As Long, nCol As Long, rw As Double
    Dim r As Range, isFirst As Boolean, isLast As Boolean
    Dim dqRef As String, edge As Variant, hdrText As String

    PlanInsights wsA
    PlanLayout

    Set ws = wb.Worksheets.Add(Before:=wb.Worksheets(1))
    ws.Name = gDash
    ws.Names.Add Name:="dash_src", RefersTo:="=""" & gTbl & """", Visible:=False
    ws.Names.Add Name:="dash_n", RefersTo:="=" & gN, Visible:=False
    ws.Tab.ThemeColor = AccentIdx()

    ' page background: light grey (theme Background 1, 5% darker)
    With ws.Cells.Interior
        .ThemeColor = xlThemeColorDark1
        .TintAndShade = -0.05
    End With
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.DisplayHeadings = False

    ' grid: narrow equal columns B .. (gN+1), thin margins on both sides
    ws.Columns("A").ColumnWidth = 2
    ws.Range(ws.Columns(2), ws.Columns(gN + 1)).ColumnWidth = UNIT_W
    ws.Columns(gN + 2).ColumnWidth = 2
    ws.Rows("1:" & (gLastRow + 3)).RowHeight = 15
    ws.Rows(1).RowHeight = 28                             ' toolbar row (buttons); outside the print area
    ws.Rows(5).RowHeight = 6
    ws.Rows(6).RowHeight = 18
    ws.Rows(10).RowHeight = 18                            ' line under each card number (trend / share)
    ws.Rows(11).RowHeight = 6                             ' gap under the cards
    If gIns > 0 Then
        ws.Rows(gB0).RowHeight = 24                       ' insights header
        For i = 1 To gIns
            ws.Rows(gB0 + i).RowHeight = 21               ' one sentence per row
        Next i
    End If
    ws.Rows(gStrip - 1).RowHeight = 6                     ' gap above the slicer strip
    ws.Rows(gTop - 1).RowHeight = 6                       ' gap above the charts
    For i = 1 To gr - 1
        ws.Rows(gTop + i * (gChartH + 1) - 1).RowHeight = 6   ' gap between chart rows
    Next i
    ws.Rows(gLastRow + 1).RowHeight = 6
    ws.Rows(gLastRow + 2).RowHeight = 6

    ' title banner (theme accent, a little darker) with white text
    With ws.Range(ws.Cells(2, 2), ws.Cells(4, gN + 1)).Interior
        .ThemeColor = AccentIdx()
        .TintAndShade = -0.25
    End With
    With ws.Range(ws.Cells(2, 2), ws.Cells(4, gN - 29))
        .Merge
        .Value = gTitle & " - DASHBOARD"
        .Font.ThemeFont = xlThemeFontMajor
        .Font.Size = 28
        .Font.Bold = True
        .Font.ThemeColor = xlThemeColorDark1
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    With ws.Range(ws.Cells(2, gN - 28), ws.Cells(4, gN + 1))
        .Merge
        .Font.Size = 11
        .Font.Italic = True
        .Font.ThemeColor = xlThemeColorDark1
        .HorizontalAlignment = xlRight
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
    End With
    SetStamp ws

    ' buttons above the banner
    AddToolbar ws

    ' KPI cards (linked to the KPI pivot, so slicers and timeline change them);
    ' card 1 = record count, cards 2.. = the measures, each with a sparkline and a trend line
    nC = 1
    MeasInfo 0, f, ag, cap, nf
    lbl(1) = "Total Records": frm(1) = PivotGet(cap): fm(1) = "#,##0": fs(1) = 28
    If gSparkK >= 2 Then
        subF(1) = ArrowFormula(wsA, 1)
        spkSrc(1) = sparkSrc(wsA, 1)
    End If
    For k = 1 To IIf(gNMeas > 3, 3, gNMeas)
        MeasInfo gMeas(k), f, ag, cap, nf
        nC = nC + 1
        lbl(nC) = cap: frm(nC) = PivotGet(cap): fm(nC) = nf: fs(nC) = 28
        If gSparkK >= 2 Then
            subF(nC) = ArrowFormula(wsA, nC)
            spkSrc(nC) = sparkSrc(wsA, nC)
        End If
    Next k

    ' "Top ..." card: reads the ranking pivot, so it ignores the slicer of its own field
    For i = 1 To 2
        t = IIf(i = 1, gPvTop1, gPvTop2)
        If t > 0 And nC < 5 Then
            MeasInfo gInsPvM(t), f, ag, cap, nf
            If ag <> "Avg" Then
                lab4 = ICell(wsA, t, False, 4): lab5 = ICell(wsA, t, False, 5)
                val4 = ICell(wsA, t, True, 4): val5 = ICell(wsA, t, True, 5)
                valTop = "IF(" & lab4 & "=""(blank)""," & val5 & "," & val4 & ")"
                nC = nC + 1
                lbl(nC) = "Top " & Pretty(gInsPvF(t))
                frm(nC) = "=IFERROR(IF(" & lab4 & "=""(blank)""," & lab5 & "," & lab4 & "),""-"")"
                fm(nC) = "General": fs(nC) = 22
                subF(nC) = "=IFERROR(TEXT(" & valTop & "," & Lit(nf) & ")&" & Lit("  (") & "&TEXT(" & valTop & "/" & _
                           IGet(wsA, t, cap) & ",""0.0%"")&" & Lit(" of the total)") & ","""")"
                Exit For
            End If
        End If
    Next i

    w = gN \ nC                                   ' exact: gN divides evenly by 1-5
    For k = 1 To nC
        c1 = 2 + (k - 1) * w
        MakeCard ws, c1, w, lbl(k), frm(k), fm(k), fs(k), subF(k), spkSrc(k)
    Next k

    ' key insights panel (live sentences, they change with the slicers)
    If gIns > 0 Then
        dqRef = "'" & Replace(gDQ, "'", "''") & "'!"
        With ws.Range(ws.Cells(gB0, 2), ws.Cells(gB0 + gIns, gN + 1)).Interior
            .ThemeColor = xlThemeColorDark1
            .TintAndShade = 0
        End With
        hdrText = "KEY INSIGHTS   -   they follow your filters; each ranking ignores the slicer of its own field"
        With ws.Range(ws.Cells(gB0, 2), ws.Cells(gB0, gN - 39))
            .Merge
            .Value = hdrText
            .Font.Size = 13
            .Font.Bold = True
            .Font.ThemeColor = AccentIdx()
            .Font.TintAndShade = -0.25
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .IndentLevel = 1
            On Error Resume Next
            .Characters(13, Len(hdrText) - 12).Font.Size = 10
            .Characters(13, Len(hdrText) - 12).Font.Bold = False
            .Characters(13, Len(hdrText) - 12).Font.Italic = True
            .Characters(13, Len(hdrText) - 12).Font.Color = RGB(120, 120, 120)
            On Error GoTo 0
        End With
        With ws.Range(ws.Cells(gB0, gN - 38), ws.Cells(gB0, gN + 1))
            .Merge
            .Formula = "=IFERROR(HYPERLINK(""#" & dqRef & "A1"",""Data quality: ""&" & dqRef & DQ_ISSUES & _
                       "&"" column(s) with issues  >""),"""")"
            .Font.Size = 11
            .Font.Underline = xlUnderlineStyleSingle
            .Font.ThemeColor = AccentIdx()
            .Font.TintAndShade = -0.25
            .HorizontalAlignment = xlRight
            .VerticalAlignment = xlCenter
            .IndentLevel = 1
        End With
        For i = 1 To gIns
            With ws.Range(ws.Cells(gB0 + i, 2), ws.Cells(gB0 + i, gN + 1))
                .Merge
                .Formula = gInsLine(i)
                .Font.Size = 13
                .Font.ThemeColor = xlThemeColorLight1
                .Font.TintAndShade = 0.15
                .HorizontalAlignment = xlLeft
                .VerticalAlignment = xlCenter
                .IndentLevel = 1
            End With
        Next i
        With ws.Range(ws.Cells(gB0, 2), ws.Cells(gB0 + gIns, gN + 1))
            For Each edge In Array(xlEdgeLeft, xlEdgeRight, xlEdgeBottom)
                With .Borders(edge)
                    .LineStyle = xlContinuous
                    .Weight = xlThin
                    .ThemeColor = xlThemeColorDark1
                    .TintAndShade = -0.15
                End With
            Next edge
            With .Borders(xlEdgeTop)
                .LineStyle = xlContinuous
                .Weight = xlThick
                .ThemeColor = AccentIdx()
            End With
        End With
    End If

    ' pivots that slicers and timeline control (insight and sparkline pivots are connected selectively)
    pvtNames = "pvtKPI"
    For k = 1 To gNSpec
        pvtNames = pvtNames & "|" & sPivot(k)
    Next k
    For k = 1 To gNInsPv
        pvtNames = pvtNames & "|pvtIns" & k
    Next k
    If gSparkK >= 2 Then pvtNames = pvtNames & "|pvtSpark"
    pvts = Split(pvtNames, "|")

    ' slicers (all the same width) and timeline strip, 8 rows from gStrip
    avail = gN: tlCols = 0
    If gDate > 0 Then
        If gNSl = 0 Then
            tlCols = gN
        Else
            tlCols = (gN * 7) \ 20                 ' about 35% for the timeline
            avail = gN - tlCols
            avail = avail - (avail Mod gNSl)       ' slicers share the rest equally...
            tlCols = gN - avail                    ' ...the timeline takes what is left
        End If
    End If
    If gNSl > 0 Then
        w = avail \ gNSl
        For k = 1 To gNSl
            c1 = 2 + (k - 1) * w
            c2 = c1 + w - 1
            rw = ws.Range(ws.Cells(gStrip, c1), ws.Cells(gStrip + 7, c2)).width
            nCol = ColsForSlicer(gDist(gSl(k)), gMaxLen(gSl(k)), rw)
            AddSlicerOrTimeline ws, wsA, pvts, gHdr(gSl(k)), "slc_" & gKey & "_" & k, Pretty(gHdr(gSl(k))), _
                ws.Range(ws.Cells(gStrip, c1), ws.Cells(gStrip + 7, c2)), False, nCol, (k = 1), (k = gNSl And gDate = 0)
        Next k
    End If
    If gDate > 0 Then
        AddSlicerOrTimeline ws, wsA, pvts, gHdr(gDate), "tl_" & gKey, Pretty(gHdr(gDate)), _
            ws.Range(ws.Cells(gStrip, gN + 2 - tlCols), ws.Cells(gStrip + 7, gN + 1)), True, 0, (gNSl = 0), True
    End If

    ' charts: same size in every row, rows aligned to the grid
    For k = 1 To gNSpec
        Set r = ChartRange(ws, k, gNSpec, isFirst, isLast)
        Set shp = AddPivotChart(ws, r, wsA.PivotTables(sPivot(k)), sType(k), sTitle(k), isFirst, isLast)
        shp.Name = "ch" & k
        StyleChart shp, sType(k), (sKind(k) = "TREND"), sNF(k)
    Next k

    ' one-page print setup for the PDF (rows 2 and below; the toolbar is left out)
    SetupPrint ws

    ' zoom: fit the top of the dashboard (banner, cards, insights, slicers and the first chart rows)
    ws.Activate
    If DASH_ZOOM > 0 Then
        ActiveWindow.Zoom = DASH_ZOOM
    Else
        ws.Range(ws.Cells(1, 1), ws.Cells(Application.WorksheetFunction.Min(gLastRow + 2, 56), gN + 2)).Select
        ActiveWindow.Zoom = True
    End If
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
    ws.Range("A1").Select
End Sub

' the four buttons in row 1; they run the macros of the workbook this code lives in
Private Sub AddToolbar(ws As Worksheet)
    Dim caps As Variant, macs As Variant, tips As Variant
    Dim i As Long, c1 As Long, r As Range, shp As Shape, pre As String

    caps = Array("Refresh", "Reset filters", "Export PDF", "Export PNG")
    macs = Array("RefreshDashboard", "ResetDashboardFilters", "ExportDashboardPDF", "ExportDashboardImage")
    tips = Array("Refresh the dashboard after the data changed", "Clear every slicer and the timeline", _
                 "Save the dashboard as a one-page PDF", "Save the dashboard as a picture")
    pre = "'" & ThisWorkbook.Name & "'!"

    For i = 0 To 3
        c1 = 2 + i * 9                                       ' 8 grid columns per button + 1 gap
        Set r = ws.Range(ws.Cells(1, c1), ws.Cells(1, c1 + 7))
        Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, r.Left, r.Top + 3, r.width, r.Height - 6)
        On Error Resume Next
        With shp
            .Name = "btn_" & caps(i)
            .AlternativeText = tips(i)
            .Line.Visible = msoFalse
            .Fill.ForeColor.ObjectThemeColor = AccentIdx()
            .Fill.ForeColor.Brightness = -0.25
            With .TextFrame2
                .VerticalAnchor = msoAnchorMiddle
                .MarginTop = 0: .MarginBottom = 0
                .TextRange.Text = caps(i)
                .TextRange.Font.Size = 11
                .TextRange.Font.Bold = msoTrue
                .TextRange.Font.Fill.ForeColor.ObjectThemeColor = msoThemeColorBackground1
                .TextRange.ParagraphFormat.Alignment = msoAlignCenter
            End With
            .OnAction = pre & macs(i)
        End With
        PinToCells shp
        On Error GoTo 0
    Next i
End Sub

' A4, one page, landscape (portrait only if the dashboard is taller than wide); toolbar row excluded
Private Sub SetupPrint(ws As Worksheet)
    Dim r As Range

    On Error Resume Next
    Set r = ws.Range(ws.Cells(2, 1), ws.Cells(gLastRow + 2, gN + 2))
    Application.PrintCommunication = False
    With ws.PageSetup
        .PrintArea = r.Address
        If r.Height > r.width * 0.95 Then
            .Orientation = xlPortrait
        Else
            .Orientation = xlLandscape
        End If
        .PaperSize = xlPaperA4
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .LeftMargin = Application.InchesToPoints(0.25)
        .RightMargin = Application.InchesToPoints(0.25)
        .TopMargin = Application.InchesToPoints(0.25)
        .BottomMargin = Application.InchesToPoints(0.25)
        .HeaderMargin = 0
        .FooterMargin = 0
        .CenterHorizontally = True
        .CenterVertically = True
        .PrintGridlines = False
        .PrintHeadings = False
    End With
    Application.PrintCommunication = True
    On Error GoTo 0
End Sub

Private Function PivotGet(cap As String) As String
    PivotGet = "=IFERROR(GETPIVOTDATA(""" & cap & """," & PivRef() & "$A$3),0)"
End Function

' how many button columns a slicer should have, from its width and the length of its text
Private Function ColsForSlicer(n As Long, maxLen As Long, w As Double) As Long
    Dim byText As Long, byCount As Long, c As Long

    byText = Int(w / (maxLen * 6.5 + 26))
    byCount = -Int(-n / 3)
    c = byText
    If byCount < c Then c = byCount
    If c > 4 Then c = 4
    If c < 1 Then c = 1
    ColsForSlicer = c
End Function

' put a chart / slicer exactly on a block of cells; a small gap only between neighbours
Private Sub FitToRange(obj As Object, r As Range, isFirst As Boolean, isLast As Boolean)
    Const GAP As Double = 3
    Dim gl As Double, gr As Double

    gl = 0: gr = 0
    If Not isFirst Then gl = GAP
    If Not isLast Then gr = GAP
    On Error Resume Next
    obj.Left = r.Left + gl
    obj.width = r.width - gl - gr
    obj.Top = r.Top
    obj.Height = r.Height
    On Error GoTo 0
End Sub

' "Move and size with cells": when a new theme changes the column widths,
' charts, slicers, buttons and the timeline all follow the cell edges and stay aligned
Private Sub PinToCells(sh As Shape)
    On Error Resume Next
    sh.Placement = xlMoveAndSize
End Sub

' the "last refreshed" text sits in the top-right block of the banner
Private Sub SetStamp(ws As Worksheet)
    Dim n As Long
    On Error Resume Next
    n = CLng(Application.Evaluate(ws.Names("dash_n").RefersTo))
    If n > 0 Then ws.Cells(2, n - 28).Value = "Last refreshed: " & Format(Now, "dd-mmm-yyyy hh:mm")
End Sub

' one KPI card: label (row 6), big number (rows 7-9, left) with an optional sparkline (rows 7-9, right),
' and a small line underneath (row 10): trend arrow or share
Private Sub MakeCard(ws As Worksheet, c1 As Long, nCols As Long, label As String, _
                     f As String, fmt As String, fontSize As Long, subF As String, sparkSrc As String)
    Dim lbl As Range, val As Range, spk As Range, subR As Range, card As Range, edge As Variant
    Dim valW As Long, sg As SparklineGroup, a As String

    valW = nCols
    If Len(sparkSrc) > 0 Then valW = nCols - (nCols \ 3)

    Set lbl = ws.Range(ws.Cells(6, c1), ws.Cells(6, c1 + nCols - 1))
    Set val = ws.Range(ws.Cells(7, c1), ws.Cells(9, c1 + valW - 1))
    Set subR = ws.Range(ws.Cells(10, c1), ws.Cells(10, c1 + nCols - 1))
    Set card = ws.Range(ws.Cells(6, c1), ws.Cells(10, c1 + nCols - 1))

    ' white card (theme Background 1)
    With card.Interior
        .ThemeColor = xlThemeColorDark1
        .TintAndShade = 0
    End With

    ' grey label (theme Text 1, lightened)
    With lbl
        .Merge
        .Value = label
        .Font.Size = 12
        .Font.ThemeColor = xlThemeColorLight1
        .Font.TintAndShade = 0.5
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    ' big number in the accent colour
    With val
        .Merge
        .NumberFormat = fmt
        .Formula = f
        .Font.Size = fontSize
        .Font.Bold = True
        .Font.ThemeColor = AccentIdx()
        .Font.TintAndShade = -0.25
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    ' sparkline in the right-hand part of the number area
    If Len(sparkSrc) > 0 Then
        Set spk = ws.Range(ws.Cells(7, c1 + valW), ws.Cells(9, c1 + nCols - 1))
        spk.Merge
        On Error Resume Next
        Set sg = spk.Cells(1, 1).SparklineGroups.Add(Type:=xlSparkLine, SourceData:=sparkSrc)
        If Not sg Is Nothing Then
            sg.SeriesColor.ThemeColor = AccentIdx()
            sg.SeriesColor.TintAndShade = -0.25
            sg.LineWeight = 2.25
            sg.Points.Markers.Visible = False
            sg.Points.Lastpoint.Visible = True
            sg.Points.Lastpoint.Color.ThemeColor = AccentIdx()
            sg.Points.Lastpoint.Color.TintAndShade = -0.25
        End If
        On Error GoTo 0
    End If

    ' small line under the number
    With subR
        .Merge
        If Len(subF) > 0 Then .Formula = subF
        .Font.Size = 11
        .Font.ThemeColor = AccentIdx()
        .Font.TintAndShade = -0.25
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    ' optional green up / red down arrows
    If TREND_COLORS And Len(subF) > 0 Then
        On Error Resume Next
        a = subR.Cells(1, 1).Address(True, True)
        subR.FormatConditions.Delete
        With subR.FormatConditions.Add(Type:=xlExpression, Formula1:="=LEFT(" & a & ",1)=" & Lit(ChrW(9650)))
            .Font.Color = RGB(0, 128, 0)
        End With
        With subR.FormatConditions.Add(Type:=xlExpression, Formula1:="=LEFT(" & a & ",1)=" & Lit(ChrW(9660)))
            .Font.Color = RGB(192, 0, 0)
        End With
        On Error GoTo 0
    End If

    ' light grey edges, thick accent line on top
    For Each edge In Array(xlEdgeLeft, xlEdgeRight, xlEdgeBottom)
        With card.Borders(edge)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ThemeColor = xlThemeColorDark1
            .TintAndShade = -0.15
        End With
    Next edge
    With card.Borders(xlEdgeTop)
        .LineStyle = xlContinuous
        .Weight = xlThick
        .ThemeColor = AccentIdx()
    End With
End Sub

Private Function AddPivotChart(ws As Worksheet, r As Range, pt As PivotTable, _
                               ct As Long, ttl As String, _
                               isFirst As Boolean, isLast As Boolean) As Shape
    Dim shp As Shape
    Set shp = ws.Shapes.AddChart2(-1, ct, r.Left, r.Top, r.width, r.Height)
    With shp.Chart
        .SetSourceData pt.TableRange1
        .HasTitle = True
        .ChartTitle.Text = ttl
        .ShowAllFieldButtons = False
    End With
    FitToRange shp, r, isFirst, isLast
    PinToCells shp
    Set AddPivotChart = shp
End Function

Private Sub StyleChart(shp As Shape, ct As Long, isTrend As Boolean, numFmt As String)
    On Error Resume Next
    With shp.Chart
        Select Case ct
            Case xlDoughnut, xlPie
                ' slices already use the theme's accent colours
                .HasLegend = True
                .Legend.Position = xlLegendPositionRight
                .SeriesCollection(1).HasDataLabels = True
                .SeriesCollection(1).DataLabels.ShowValue = False
                .SeriesCollection(1).DataLabels.ShowPercentage = True
            Case xlLineMarkers, xlRadarMarkers
                .HasLegend = False
                .SeriesCollection(1).Format.Line.ForeColor.ObjectThemeColor = AccentIdx()
                .SeriesCollection(1).Format.Line.Weight = 3
                .SeriesCollection(1).Format.Fill.ForeColor.ObjectThemeColor = AccentIdx()
                .Axes(xlValue).TickLabels.NumberFormatLinked = False
                .Axes(xlValue).TickLabels.NumberFormat = numFmt
                If ct = xlRadarMarkers Then .Axes(xlValue).TickLabelPosition = xlNone   ' no scale numbers over the day names
            Case xlArea
                .HasLegend = False
                .SeriesCollection(1).Format.Fill.ForeColor.ObjectThemeColor = AccentIdx()
                .SeriesCollection(1).Format.Fill.Transparency = 0.3
                .Axes(xlValue).TickLabels.NumberFormatLinked = False
                .Axes(xlValue).TickLabels.NumberFormat = numFmt
                ZeroBase shp.Chart
            Case Else
                .HasLegend = False
                .SeriesCollection(1).Format.Fill.ForeColor.ObjectThemeColor = AccentIdx()
                .SeriesCollection(1).HasDataLabels = True
                .SeriesCollection(1).DataLabels.NumberFormat = numFmt
                .Axes(xlValue).TickLabels.NumberFormatLinked = False
                .Axes(xlValue).TickLabels.NumberFormat = numFmt
                ZeroBase shp.Chart
                If ct = xlBarClustered Then
                    .Axes(xlCategory).ReversePlotOrder = True
                    .Axes(xlCategory).TickLabelSpacing = 1          ' show every name
                End If
        End Select
        If isTrend And gGrain = "D" Then .Axes(xlCategory).CategoryType = xlCategoryScale
        .ChartArea.Font.Size = 14
        .ChartTitle.Font.Size = 20
        If ct = xlBarClustered Then .Axes(xlCategory).TickLabels.Font.Size = 10   ' (the 14pt above would undo it)
    End With
End Sub

' start the value axis at zero, unless some value is negative (then Excel's own range is kept)
Private Sub ZeroBase(ch As Chart)
    Dim v As Variant, i As Long, neg As Boolean
    On Error Resume Next
    v = ch.SeriesCollection(1).Values
    For i = LBound(v) To UBound(v)
        If IsNumeric(v(i)) Then
            If v(i) < 0 Then neg = True
        End If
    Next i
    If Not neg Then ch.Axes(xlValue).MinimumScale = 0
End Sub

' does this slicer / timeline belong to the dashboard of the current data sheet?
Private Function CacheIsOurs(sc As SlicerCache) As Boolean
    On Error Resume Next
    CacheIsOurs = (sc.PivotTables(1).Parent.Name = gCalc)
End Function

' clear a timeline: the timeline's own method, then the filter on the pivot field itself
Private Sub ClearTimeline(sc As SlicerCache)
    On Error Resume Next
    sc.TimelineState.ClearDateFilter
    Err.Clear
    sc.PivotTables(1).PivotFields(sc.SourceName).ClearAllFilters
    Err.Clear
End Sub

Private Sub AddSlicerOrTimeline(wsD As Worksheet, wsA As Worksheet, pvts As Variant, _
                                fld As String, cacheName As String, cap As String, _
                                r As Range, isTimeline As Boolean, nCols As Long, _
                                isFirst As Boolean, isLast As Boolean)
    Dim sc As SlicerCache, sl As Slicer, i As Long, maxCols As Long, t As Long, skip As Boolean

    On Error Resume Next
    If isTimeline Then
        Set sc = wb.SlicerCaches.Add2(wsA.PivotTables(pvts(0)), fld, cacheName, xlTimeline)
    Else
        Set sc = wb.SlicerCaches.Add2(wsA.PivotTables(pvts(0)), fld, cacheName)
    End If
    If sc Is Nothing Then
        MsgBox "Could not add the " & IIf(isTimeline, "timeline", "slicer") & " for '" & fld & "'." & _
               IIf(isTimeline, vbCrLf & "The date column may contain blanks or non-date values.", ""), vbInformation
        Exit Sub
    End If
    On Error GoTo 0

    ' connect the pivots; a ranking pivot is NOT connected to the slicer on its own field,
    ' and the trend pivots (insight trend + sparklines) are NOT connected to the timeline
    For i = 1 To UBound(pvts)
        skip = False
        If Left$(pvts(i), 6) = "pvtIns" Then
            t = CLng(Mid$(pvts(i), 7))
            If isTimeline Then
                If gInsPvKind(t) = "TREND" Then skip = True
            Else
                If gInsPvF(t) = fld Then skip = True
            End If
        ElseIf pvts(i) = "pvtSpark" Then
            If isTimeline Then skip = True
        End If
        If Not skip Then sc.PivotTables.AddPivotTable wsA.PivotTables(pvts(i))
    Next i

    Set sl = sc.Slicers.Add(wsD, , cacheName & "_sl", cap, r.Top, r.Left, r.width, r.Height)

    ' built-in styles Light1..Light6 follow theme Accent 1..6
    On Error Resume Next
    If isTimeline Then
        If gGrain = "Y" Then
            sc.TimelineState.Level = xlTimelineLevelYears
        ElseIf gGrain = "M" Then
            sc.TimelineState.Level = xlTimelineLevelMonths
        Else
            sc.TimelineState.Level = xlTimelineLevelDays
        End If
        sl.Style = "TimeSlicerStyleLight" & (AccentIdx() - 4)
    Else
        sl.Style = "SlicerStyleLight" & (AccentIdx() - 4)
        ' never ask for more button columns than the width can hold
        maxCols = Int(r.width / 65)
        If maxCols < 1 Then maxCols = 1
        If nCols > maxCols Then nCols = maxCols
        If nCols > 0 Then sl.NumberOfColumns = nCols
        sl.RowHeight = 24
    End If
    On Error GoTo 0

    ' final snap to the cell grid (done last, after the style has been applied),
    ' then tie it to the cells so a theme change cannot pull it out of line
    FitToRange sl, r, isFirst, isLast
    On Error Resume Next
    PinToCells sl.Shape
    On Error GoTo 0
End Sub
