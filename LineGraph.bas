Option Explicit
' ===== style, taken from resize.m (550x400 px figure) =====
Private Const FONT_NAME     As String = "Arial"
Private Const MAT_FIG_W_PT  As Double = 412.5    ' 550 px @ 96 dpi
Private Const MAT_ASPECT    As Double = 1.375    ' 550/400
Private Const MAT_FS_TICKS  As Double = 13.5     ' resize.m: axes FontSize
Private Const MAT_FS_LABEL  As Double = 16       ' resize.m: x/ylabel FontSize
Private Const MAT_LINEW     As Double = 0.5      ' MATLAB default line width
Private Const MAT_PLOTW     As Double = 2        ' xgrapher: plot LineWidth
Private Const MAT_MS        As Double = 18       ' xgrapher: ms (MarkerSize, MATLAB pts)
Private Const CH_WIDTH_IN   As Double = 5        ' default figure width (in) when the Width cell is blank
Private Const WIDTH_CELL    As String = "B10"     ' figure width in inches (1-20)
Private Const PA_LEFT       As Double = 0.1505   ' resize.m axes Position
Private Const PA_TOP        As Double = 0.071
Private Const PA_WIDTH      As Double = 0.8
Private Const PA_HEIGHT     As Double = 0.75
Private Const LG_RIGHT      As Double = 0.938    ' 'northeast'
Private Const LG_TOP        As Double = 0.086
Private Const LG_LINESP     As Double = 1.45
Private Const LG_MAX_GROW   As Double = 2        ' an axis may grow to this many times its span for labels
Private Const TICK_OFFSET   As Long = 20
Private Const DO_LABELS     As Boolean = True    ' xgrapher: dolabels
Private Const LABEL_FS      As Double = 10       ' point-label font size (pt, not scaled)
' settings cells on the Buttons sheet of this workbook
Private Const SETTINGS_SHEET As String = "Buttons"
Private Const FIG_DIR       As String = _
    "C:\Users\rcastellano\OneDrive - Chasm Advanced Materials\Performance Additives Team\General\Fig Pix"   ' PNG of every chart
' settings cells (fixed addresses) on that sheet
Private Const LINE_CELL      As String = "I10"     ' 1 = connecting lines, 0 = markers only
Private Const SCHEME_CELL    As String = "A10"     ' standard / stoplight / green->red
Private Const MARKER_CELL    As String = "J10"     ' marker size in pt (2-72); blank = default
Private Const LINEW_CELL     As String = "K10"     ' line + marker outline width in pt; blank = default
Private Const LBLPOS_CELL    As String = "C10"     ' point labels: right, above, below, left, in, upper right or auto
Private Const LP_UPRIGHT     As Long = 9001       ' "upper right": not an Excel position; Right, then moved up
Private Const LP_AUTO        As Long = 9002       ' "auto": each label where it collides least
Private Const LEGOFF_CELL    As String = "E10"     ' "off" = no legend
Private Const LEGOVER_CELL   As String = "F10"     ' legend that fits no corner: right (default) / above; "force right" / "force above" skip the corners
Private Const LBLFS_CELL     As String = "D10"     ' point-label font size in pt; blank = LABEL_FS
Private Const LOGOPOS_CELL   As String = "G10"     ' logo: auto, upper left/right, lower left/right, above
Private Const LOGO_DIR       As String = _
    "C:\Users\rcastellano\OneDrive - Chasm Advanced Materials\Performance Additives Team\Logos\External"
Private Const LOGO_W        As Double = 90       ' default logo width (pt, 1.25 in); height keeps the picture's shape
Private Const LOGOW_CELL    As String = "H10"   ' logo width in inches; blank = LOGO_W
Private Const LG_GAP_ABOVE   As Double = 6        ' gap between a logo above the plot and the plot (pt)
' =========================================================

Private ovr As Object                 ' this graph's own settings (ReadOverrides), or Nothing

Sub GenerateLineGraph()
    Dim src As Range, tws As Worksheet, scope As Range, ur As Range
    Dim cel As Range, tags As Collection, i As Long, nextTop As Double, prevLeft As Double
    Dim wi As Long

    '--- 1. pick the range (you can switch workbooks in this dialog) --------
    On Error Resume Next
    ' clicked from XMaster: bring the most recently used other workbook window
    ' to the front, so the data is there to select
    ' (Windows lists windows front to back; activating the second one keeps
    ' XMaster just behind it, where ActivateNext would send it to the back)
    If ActiveWorkbook Is ThisWorkbook Then
        For wi = 2 To Application.Windows.Count
            If Application.Windows(wi).Visible And _
               Not Application.Windows(wi).Parent Is ThisWorkbook Then
                Application.Windows(wi).Activate
                Exit For
            End If
        Next wi
    End If
    Set src = Application.InputBox( _
        Prompt:="Switch to the workbook you want, then select/drag the data block." & vbCrLf & _
                "Every 'graph' and 'bargraph' tag in the selection makes its own chart.", _
        Title:="Generate Graphs", Type:=8)
    On Error GoTo 0
    If src Is Nothing Then Exit Sub
    Set tws = src.Worksheet
    Set ur = tws.UsedRange
    Set scope = Application.Intersect(src, ur)
    If scope Is Nothing Then MsgBox "That selection contains no data.", vbExclamation: Exit Sub

    '--- 2. every graph / bargraph tag in the selection makes its own chart --
    ' (either graph button takes both kinds: a bargraph tag is drawn by the
    ' BarGraph module's BuildBarGraph, a graph tag here)
    Set tags = New Collection
    For Each cel In scope.Cells
        If IsTag(cel.Value) Or LCase$(CellText(cel.Value)) = "bargraph" Then tags.Add cel
    Next cel
    If tags.Count = 0 Then
        MsgBox "Could not find a 'graph' or 'bargraph' tag inside the selection.", vbExclamation
        Exit Sub
    End If
    For i = 1 To tags.Count
        If LCase$(CellText(tags(i).Value)) = "bargraph" Then
            BarGraph.BuildBarGraph src, tws, scope, ur, tags(i), i, nextTop, prevLeft
        Else
            BuildLineGraph src, tws, scope, ur, tags(i), i, nextTop, prevLeft
        End If
    Next i
    src.Select
End Sub

' Empty cell, or a formula showing "" (not an error value such as #N/A).
Private Function IsBlankValue(v As Variant) As Boolean
    If IsEmpty(v) Then
        IsBlankValue = True
    ElseIf VarType(v) = vbString Then
        IsBlankValue = (Len(Trim$(v)) = 0)
    End If
End Function

' "graph", "graph linlog", "graph loglin" or "graph loglog" (any case)
Private Function IsTag(v As Variant) As Boolean
    Dim t As String
    If VarType(v) <> vbString Then Exit Function
    t = LCase$(Trim$(v))
    IsTag = (t = "graph" Or t = "graph linlog" Or t = "graph loglin" Or t = "graph loglog")
End Function

' One chart for the tag in cell f. Its data runs down from the tag and ends
' at two blank rows in the X/Y columns, the next graph tag in the X column,
' or the end of the selection (xgrapher). Charts go to the right of the
' selection at the tag's row, below the previous chart if they'd overlap.
Public Sub BuildLineGraph(src As Range, tws As Worksheet, scope As Range, ur As Range, _
                           ByVal f As Range, ByVal gIdx As Long, ByRef nextTop As Double, _
                          ByRef prevLeft As Double)
    Dim chL As Double, chT As Double
    Dim tagR As Long, tagC As Long
    Dim xC As Long, yC As Long, e1C As Long, e2C As Long, nameC As Long
    Dim r As Long, j As Long, lastR As Long, p As Long, endR As Long, stopC As Long
    Dim blkRow() As Long, rc() As Long, blkLab() As String
    Dim nBlk As Long, nPts As Long
    Dim inBlk As Boolean, firstR As Long
    Dim b As Variant, c As Variant
    Dim tag As String, xLog As Boolean, yLog As Boolean
    Dim xTitle As String, yTitle As String
    Dim hasE1 As Boolean, hasE2 As Boolean
    Dim minX As Double, maxX As Double, minY As Double, maxY As Double
    Dim gotX As Boolean, gotY As Boolean
    Dim dv As Double
    Dim co As ChartObject, ch As Chart, mks As Variant
    Dim xRng As Range, yRng As Range, e1Rng As Range, e2Rng As Range
    Dim W As Double, H As Double, sc As Double
    Dim fsT As Double, fsA As Double, fsL As Double
    Dim wAX As Double, wPL As Double, msz As Double, errW As Double
    Dim axMax As Double, axStep As Double, axMin As Double
    Dim lblC() As Long, fsTx As Double, legCorner As Long, legExtraW As Double, legExtraH As Double
    Dim useLine As Boolean, scheme As String, clr() As Long, mSet As Double, lwSet As Double
    Dim lblPos As Long, lblFs As Double
    Dim logoName As String, logoShp As Shape, logoW As Double, logoH As Double
    Dim logoCorner As Long, topBand As Double, topShift As Double

    Dim useHdr As Boolean, hE As Long, hX As Long, hN As Long

    tagR = f.Row: tagC = f.Column
    tag = LCase$(Trim$(CStr(f.Value)))
    If Len(tag) = 12 Then
        xLog = (Mid$(tag, 7, 3) = "log")
        yLog = (Mid$(tag, 10, 3) = "log")
    End If

    xC = tagC: yC = tagC + 1: e1C = tagC + 2: e2C = tagC + 3: nameC = tagC - 1
    If nameC < 1 Then MsgBox "The 'graph' tag needs a legend column to its left.", vbExclamation: Exit Sub

    ' a "logo" tag in the tag's column names the logo in the cell to its left
    logoName = FindLogoName(tws, tagR, xC, scope.Row + scope.Rows.Count)

    ' axis labels live one row below the tag (xgrapher: xdata{i+1,j}, xdata{i+1,j+1})
    b = tws.Cells(tagR + 1, xC).Value
    If Not IsNum(b) Then xTitle = CellText(b)
    b = tws.Cells(tagR + 1, yC).Value
    If Not IsNum(b) Then yTitle = CellText(b)

    lastR = Application.Min(scope.Row + scope.Rows.Count - 1, ur.Row + ur.Rows.Count - 1)
    ' the graph's rows end at two fully empty rows (name column to last header column)
    lastR = Application.Min(lastR, GraphEndRow(tws, tagR, xC, lastR + 1))
    Set ovr = ReadOverrides(tws, tagR, xC, lastR)   ' its own settings
    If lastR < tagR + 2 Then MsgBox "No data rows found below the tag.", vbExclamation: Exit Sub

    '--- 3. blocks = SERIES (blank X+Y pair separates blocks) ---------------
    ReDim blkRow(1 To lastR - tagR + 2)
    ReDim blkLab(1 To lastR - tagR + 2)
    ReDim rc(1 To lastR - tagR + 2)
    ReDim lblC(1 To lastR - tagR + 2)
    inBlk = False
    ' A series runs until a row where X and Y are BOTH blank; a row with only
    ' one value (or #N/A) stays in the series and simply has no point. Each
    ' series range spans its first row (where its name is) to its last row
    ' with both values numeric; a block with no numeric pair is no series.
    For r = tagR + 2 To lastR
        b = tws.Cells(r, xC).Value
        c = tws.Cells(r, yC).Value
        If IsTag(b) Then Exit For                    ' the next graph starts here
        If IsBlankValue(b) And IsBlankValue(c) Then
            inBlk = False                            ' X and Y both blank: new series
            firstR = 0
        Else
            If firstR = 0 Then firstR = r            ' the block's first row
            If IsNum(b) And IsNum(c) Then
                If Not inBlk Then
                    nBlk = nBlk + 1
                    blkRow(nBlk) = firstR
                    blkLab(nBlk) = CellText(tws.Cells(firstR, nameC).Value)
                    inBlk = True
                End If
                rc(nBlk) = r - blkRow(nBlk) + 1      ' through this row
                dv = CDbl(b)
                If Not gotX Then minX = dv: maxX = dv: gotX = True
                If dv < minX Then minX = dv
                If dv > maxX Then maxX = dv
                dv = CDbl(c)
                If Not gotY Then minY = dv: maxY = dv: gotY = True
                If dv < minY Then minY = dv
                If dv > maxY Then maxY = dv
                If IsNum(tws.Cells(r, e1C).Value) Then hasE1 = True
                If IsNum(tws.Cells(r, e2C).Value) Then hasE2 = True
            End If
        End If
    Next r
    If nBlk = 0 Then MsgBox "No numeric X/Y pairs found below the tag in " & _
                            f.Address(False, False) & ".", vbExclamation: Exit Sub
    ' Columns right of Y (+/-Y, +/-X, labels) count only up to the first column
    ' that is blank over all the graph's data rows, so a neighbouring table
    ' beyond a blank column is never read as error bars or labels.
    endR = blkRow(nBlk) + rc(nBlk) - 1
    stopC = e1C
    Do While stopC <= e2C + 1
        If Application.CountA(tws.Range(tws.Cells(blkRow(1), stopC), tws.Cells(endR, stopC))) = 0 Then Exit Do
        stopC = stopC + 1
    Loop
    If e1C >= stopC Then hasE1 = False
    If e2C >= stopC Then hasE2 = False
    For j = 1 To nBlk
        If rc(j) > nPts Then nPts = rc(j)
        ' text labels sit in the first non-numeric column after X,Y (xgrapher:
        ' j+2 if no error columns, j+3 after +/-Y, j+4 after +/-Y and +/-X).
        ' An empty column ends the search, so text further right (another
        ' table next to the data) is never taken as labels.
        If ColHasText(tws, blkRow(j), rc(j), e1C) Then
            lblC(j) = e1C
        ElseIf ColIsBlank(tws, blkRow(j), rc(j), e1C) Then
            lblC(j) = 0
        ElseIf ColHasText(tws, blkRow(j), rc(j), e2C) Then
            lblC(j) = e2C
        ElseIf ColIsBlank(tws, blkRow(j), rc(j), e2C) Then
            lblC(j) = 0
        ElseIf e2C + 1 < stopC And _
               Application.CountA(tws.Cells(blkRow(j), e2C + 1).Resize(rc(j), 1)) > 0 Then
            lblC(j) = e2C + 1
        End If
    Next j

    ' "errorbar" / "errorbarx" / "note" headers right of Y override all of the
    ' above: only the tagged columns are used
    If HeaderCols(tws, tagR + 1, yC + 1, endR, hE, hX, hN) Then
        hasE1 = False: hasE2 = False
        If hE > 0 Then
            e1C = hE: hasE1 = ColHasNum(tws, blkRow(1), endR - blkRow(1) + 1, e1C)
        End If
        If hX > 0 Then
            e2C = hX: hasE2 = ColHasNum(tws, blkRow(1), endR - blkRow(1) + 1, e2C)
        End If
        For j = 1 To nBlk
            lblC(j) = 0
            If hN > 0 Then
                If Not ColIsBlank(tws, blkRow(j), rc(j), hN) Then lblC(j) = hN
            End If
        Next j
    End If

    '--- 4. size + scaled type / line weights ------------------------------
    ' Only the width follows the Width cell: the height, type, line weights and
    ' the plot's left and right margins stay those of the default width, so a
    ' wider figure just has a wider plot (whole pixels, so every chart of a
    ' width is the same size)
    W = Px(ReadWidthIn() * 72): H = Px(BaseW() / MAT_ASPECT)
    sc = BaseW() / MAT_FIG_W_PT
    fsT = Application.Max(1, Round(MAT_FS_TICKS * sc, 1))
    fsA = Application.Max(1, Round(MAT_FS_LABEL * sc, 1))
    fsL = fsT
    fsTx = LABEL_FS
    wAX = Application.Max(0.25, Round(MAT_LINEW * sc, 2))
    wPL = Application.Max(0.25, Round(MAT_PLOTW * sc, 2))
    msz = Application.Min(72, Application.Max(2, Round(MAT_MS * sc * 0.5, 0)))

    '--- 4b. line / colour settings from the Buttons sheet ----------------
    ReadSettings useLine, scheme, mSet, lwSet, lblPos, lblFs
    If lblFs > 0 Then fsTx = lblFs           ' Label font size setting overrides the default
    ' error bars use the marker outline width: Line Width (I7) when set, else
    ' the plot line width, or Excel's 0.75 pt default border for markers only
    If lwSet > 0 Then
        errW = lwSet
    ElseIf useLine Then
        errW = wPL
    Else
        errW = 0.75
    End If
    If mSet > 0 Then msz = mSet               ' Marker Size setting overrides the default
    clr = SeriesColors(scheme, nBlk)

    '--- 5. new chart (nothing existing is deleted) ------------------------
    ' placed beside its own data: right of the graph's last column, level with
    ' its tag; a chart in the same place as the one made before it in this run
    ' goes below that one instead of on top of it
    chL = tws.Cells(tagR, GraphRightCol(tws, tagR, tagC, lastR) + 1).Left + 12
    chT = tws.Cells(tagR, 1).Top
    If gIdx > 1 And Abs(chL - prevLeft) < W And chT < nextTop Then chT = nextTop
    Set co = tws.ChartObjects.Add(Left:=chL, Top:=chT, Width:=W, Height:=H)
    prevLeft = chL
    co.Name = "LineGraph_" & Format$(Now, "yyyymmdd_hhmmss") & "_" & gIdx
    co.Placement = xlFreeFloating
    Set ch = co.Chart
    If useLine Then ch.ChartType = xlXYScatterLines Else ch.ChartType = xlXYScatter
    ch.DisplayBlanksAs = xlNotPlotted            ' a blank cell is no point, not zero
    Do While ch.SeriesCollection.Count > 0
        ch.SeriesCollection(1).Delete
    Loop

    ' xgrapher marker order 'o^sdv<>'
    mks = Array(xlMarkerStyleCircle, xlMarkerStyleTriangle, xlMarkerStyleSquare, _
                xlMarkerStyleDiamond, xlMarkerStyleTriangle, xlMarkerStyleX, xlMarkerStyleStar)

    '--- 6. one series per block, wired to the source cells ----------------
    For j = 1 To nBlk
        Set xRng = tws.Cells(blkRow(j), xC).Resize(rc(j), 1)
        Set yRng = tws.Cells(blkRow(j), yC).Resize(rc(j), 1)
        Set e1Rng = tws.Cells(blkRow(j), e1C).Resize(rc(j), 1)
        Set e2Rng = tws.Cells(blkRow(j), e2C).Resize(rc(j), 1)
        With ch.SeriesCollection.NewSeries
            If Len(blkLab(j)) > 0 Then
                .Name = "='" & tws.Name & "'!" & tws.Cells(blkRow(j), nameC).Address(True, True)
            Else
                .Name = "Series " & j
            End If
            .XValues = xRng
            .Values = yRng
            .MarkerStyle = mks((j - 1) Mod 7)
            .MarkerSize = msz
            .MarkerForegroundColor = clr(j)
            ' MATLAB MarkerFaceColor = 0.5 + 0.5*color  (lightened fill)
            .MarkerBackgroundColor = RGB( _
                128 + (clr(j) And &HFF&) \ 2, _
                128 + ((clr(j) \ &H100&) And &HFF&) \ 2, _
                128 + ((clr(j) \ &H10000) And &HFF&) \ 2)
            ' Excel ties the marker outline to the series line format, so the
            ' Line Width setting sets both. With markers only (Line = 0) the
            ' line still gets the series colour, so switching it on by hand
            ' (Format Data Series > Line > Solid line) gives the right colour;
            ' touching the line format switches a connecting line on, so it is
            ' switched off again and the marker colours re-applied: no line,
            ' ever, when Line is 0.
            If useLine Then
                .Format.Line.Visible = msoTrue
                .Format.Line.ForeColor.RGB = clr(j)
                If lwSet > 0 Then .Format.Line.Weight = lwSet Else .Format.Line.Weight = wPL
            Else
                .Format.Line.Visible = msoTrue
                .Format.Line.ForeColor.RGB = clr(j)
                If lwSet > 0 Then .Format.Line.Weight = lwSet
                .Format.Line.Visible = msoFalse
                .MarkerForegroundColor = clr(j)
                .MarkerBackgroundColor = RGB( _
                    128 + (clr(j) And &HFF&) \ 2, _
                    128 + ((clr(j) \ &H100&) And &HFF&) \ 2, _
                    128 + ((clr(j) \ &H10000) And &HFF&) \ 2)
            End If
            ' col 3 = +/- Y error, col 4 = +/- X error (xgrapher errorbar signature)
            If hasE1 And lblC(j) <> e1C Then
                .ErrorBar Direction:=xlY, Include:=xlBoth, _
                          Type:=xlErrorBarTypeCustom, Amount:=e1Rng, MinusValues:=e1Rng
                With .ErrorBars
                    .EndStyle = xlCap
                    .Format.Line.Visible = msoTrue
                    .Format.Line.ForeColor.RGB = clr(j)
                    .Format.Line.Weight = errW
                End With
            End If
            If hasE2 And lblC(j) <> e1C And lblC(j) <> e2C Then
                .ErrorBar Direction:=xlX, Include:=xlBoth, _
                          Type:=xlErrorBarTypeCustom, Amount:=e2Rng, MinusValues:=e2Rng
                With .ErrorBars
                    .EndStyle = xlCap
                    .Format.Line.Visible = msoTrue
                    .Format.Line.ForeColor.RGB = clr(j)
                    .Format.Line.Weight = errW
                End With
            End If
        End With
    Next j

    '--- 7. chart area / fonts --------------------------------------------
    With ch.ChartArea                            ' figure background: no fill
        .Format.Fill.Visible = msoFalse
        .Format.Line.Visible = msoFalse
    End With
    With ch.ChartArea.Font
        .Name = FONT_NAME: .Size = fsT: .Color = RGB(0, 0, 0): .Bold = False
    End With

    '--- 7b. point text labels (after the ChartArea font, which would resize them)
    If DO_LABELS Then
        For j = 1 To nBlk
            If lblC(j) > 0 Then
                AddPointLabels ch.SeriesCollection(j), _
                               tws.Cells(blkRow(j), lblC(j)).Resize(rc(j), 1), fsTx, lblPos, _
                               tws.Cells(blkRow(j), xC).Resize(rc(j), 1), tws.Cells(blkRow(j), yC).Resize(rc(j), 1)
            End If
        Next j
    End If

    '--- 8. axes ----------------------------------------------------------
    With ch.Axes(xlValue)
        If yLog Then
            .ScaleType = xlScaleLogarithmic
            .MinimumScaleIsAuto = True
            .MaximumScaleIsAuto = True
        Else
            ' fitted to the data like X; starts at 0 only when that adds little
            NiceRange minY, maxY, axMin, axMax, axStep
            .MaximumScale = axMax
            .MinimumScale = axMin
            .MajorUnit = axStep
        End If
        .HasMajorGridlines = False
        .HasMinorGridlines = False
        .MajorTickMark = xlTickMarkInside
        .MinorTickMark = xlTickMarkNone
        .TickLabelPosition = xlTickLabelPositionNextToAxis
        .TickLabels.Font.Name = FONT_NAME
        .TickLabels.Font.Size = fsT
        .Format.Line.Visible = msoTrue
        .Format.Line.ForeColor.RGB = RGB(0, 0, 0)
        .Format.Line.Weight = wAX
        .HasTitle = (Len(yTitle) > 0)
        If Len(yTitle) > 0 Then
            With .AxisTitle
                .Orientation = xlUpward
                .Text = yTitle
                LinkTitle ch.Axes(xlValue).AxisTitle, tws.Cells(tagR + 1, yC)
                .Font.Name = FONT_NAME
                .Font.Size = fsA
                .Font.Bold = False
                .Font.Color = RGB(0, 0, 0)
            End With
        End If
    End With
    On Error Resume Next
    ch.Axes(xlValue).TickLabels.Offset = TICK_OFFSET
    On Error GoTo 0

    With ch.Axes(xlCategory)
        If xLog Then
            .ScaleType = xlScaleLogarithmic
            .MinimumScaleIsAuto = True
            .MaximumScaleIsAuto = True
        Else
            ' fitted to the data; starts at 0 only when that adds little
            NiceRange minX, maxX, axMin, axMax, axStep
            .MaximumScale = axMax
            .MinimumScale = axMin
            .MajorUnit = axStep
        End If
        .HasMajorGridlines = False
        .HasMinorGridlines = False
        .MajorTickMark = xlTickMarkInside
        .MinorTickMark = xlTickMarkNone
        .TickLabelPosition = xlTickLabelPositionNextToAxis
        .TickLabels.Font.Name = FONT_NAME
        .TickLabels.Font.Size = fsT
        .Format.Line.Visible = msoTrue
        .Format.Line.ForeColor.RGB = RGB(0, 0, 0)
        .Format.Line.Weight = wAX
        .HasTitle = (Len(xTitle) > 0)
        If Len(xTitle) > 0 Then
            With .AxisTitle
                .Text = xTitle
                LinkTitle ch.Axes(xlCategory).AxisTitle, tws.Cells(tagR + 1, xC)
                .Font.Name = FONT_NAME
                .Font.Size = fsA
                .Font.Bold = False
                .Font.Color = RGB(0, 0, 0)
            End With
        End If
    End With
    On Error Resume Next
    ch.Axes(xlCategory).TickLabels.Offset = TICK_OFFSET
    ' each axis crosses the other at its minimum, so the X axis stays at the
    ' bottom and the Y axis at the left even when the data is all negative
    ch.Axes(xlValue).Crosses = xlMinimum
    ch.Axes(xlCategory).Crosses = xlMinimum
    ' tick labels keep following the number format of the data cells, so a
    ' format changed on the sheet later changes the axis too
    ch.Axes(xlValue).TickLabels.NumberFormatLinked = True
    ch.Axes(xlCategory).TickLabels.NumberFormatLinked = True
    On Error GoTo 0

    '--- 9. legend --------------------------------------------------------
    ch.HasLegend = True
    With ch.Legend
        .Position = xlLegendPositionCorner
        .IncludeInLayout = False
        .Font.Name = FONT_NAME
        .Font.Size = fsL
        .Font.Bold = False
        .Format.Fill.Visible = msoTrue
        .Format.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .Format.Line.Visible = msoTrue
        .Format.Line.ForeColor.RGB = RGB(0, 0, 0)
        .Format.Line.Weight = wAX
    End With
    On Error Resume Next
    ch.Legend.Height = nBlk * fsL * LG_LINESP + 4
    On Error GoTo 0

    '--- 10. plot box -----------------------------------------------------
    With ch.PlotArea                             ' axis background: white
        .Format.Fill.Visible = msoTrue
        .Format.Fill.Solid
        .Format.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .Format.Line.Visible = msoTrue
        .Format.Line.ForeColor.RGB = RGB(0, 0, 0)
        .Format.Line.Weight = wAX
    End With

    Application.ScreenUpdating = True
    On Error Resume Next
    tws.Parent.Activate
    tws.Activate
    co.Activate
    For p = 1 To 2
        With ch.PlotArea
            .InsideLeft = Px(PA_LEFT * BaseW())
            .InsideTop = Px(PA_TOP * H)
            .InsideWidth = Px(W - (1 - PA_WIDTH) * BaseW())
            .InsideHeight = Px(PA_HEIGHT * H)
        End With
    Next p
    ch.Legend.Left = W - (1 - LG_RIGHT) * BaseW() - ch.Legend.Width
    ch.Legend.Top = LG_TOP * H
    On Error GoTo 0

    ' pick the corner / column count that covers no data, raising the axis
    ' maxima if no corner is clear (falls back to top-right on any error)
    If Len(logoName) > 0 Then
        Set logoShp = AddLogo(ch, logoName)
        If Not logoShp Is Nothing Then logoW = logoShp.Width: logoH = logoShp.Height
    End If
    PlaceLegend ch, tws, W, H, nBlk, fsL * LG_LINESP, msz, fsTx, useLine, xLog, yLog, _
                blkRow, rc, xC, yC, IIf(hasE1, e1C, 0), lblC, lblPos, _
                logoW, logoH, ReadLogoPos(), logoCorner, topBand, legCorner, legExtraW, legExtraH
    If legCorner = -1 Then ch.HasLegend = False         ' Buttons!E10 = off
    topShift = Px(topBand)                       ' logo above: plot moves down

    On Error Resume Next
    For p = 1 To 2
        With ch.PlotArea
            .InsideLeft = Px(PA_LEFT * BaseW())
            .InsideTop = Px(PA_TOP * H) + topShift
            .InsideWidth = Px(W - (1 - PA_WIDTH) * BaseW())
            .InsideHeight = Px(PA_HEIGHT * H)
        End With
    Next p
    src.Select
    On Error GoTo 0

    On Error Resume Next
    ch.HasTitle = False
    ch.SetElement msoElementChartTitleNone
    On Error GoTo 0
    co.Width = W + Px(legExtraW): co.Height = H + Px(legExtraH)   ' wider/taller only for an outside legend
    AnchorLegend ch, legCorner, W, H, topShift   ' last, once nothing else will move
    If Not logoShp Is Nothing Then AnchorLogo ch, logoShp, logoCorner, H, logoW, logoH, legCorner
    If DO_LABELS And lblPos = LP_UPRIGHT Then RaiseLabels ch, tws, nBlk, blkRow, rc, xC, yC, lblC
    If DO_LABELS And lblPos = LP_AUTO Then _
        ArrangeLabels ch, tws, nBlk, blkRow, rc, xC, yC, lblC, msz, useLine, xLog, yLog
    ch.Refresh                               ' draw the final layout now
    nextTop = co.Top + co.Height + 12
    SaveFigure co                            ' PNG copy in FIG_DIR
End Sub

' True if every cell in column c, rows r0..r0+n-1, is empty.
Private Function ColIsBlank(ws As Worksheet, r0 As Long, n As Long, c As Long) As Boolean
    ColIsBlank = (Application.CountA(ws.Cells(r0, c).Resize(n, 1)) = 0)
End Function

' True if any cell in column c, rows r0..r0+n-1, holds a number.
Private Function ColHasNum(ws As Worksheet, r0 As Long, n As Long, c As Long) As Boolean
    Dim i As Long
    For i = 0 To n - 1
        If IsNum(ws.Cells(r0 + i, c).Value) Then ColHasNum = True: Exit Function
    Next i
End Function

' True if any cell in column c, rows r0..r0+n-1, holds non-blank text.
Private Function ColHasText(ws As Worksheet, r0 As Long, n As Long, c As Long) As Boolean
    Dim i As Long, v As Variant
    For i = 0 To n - 1
        v = ws.Cells(r0 + i, c).Value
        If VarType(v) = vbString Then
            If Len(Trim$(v)) > 0 Then ColHasText = True: Exit Function
        End If
    Next i
End Function

' Data labels to the right of each point, text taken from lblRng (xgrapher:
' text(x, y, label, 'HorizontalAlignment', 'left', 'VerticalAlignment', 'middle')).
Private Sub AddPointLabels(ser As Series, lblRng As Range, fs As Double, ByVal lblPos As Long, _
                           xRng As Range, yRng As Range)
    Dim i As Long, v As Variant, linked As Boolean

    ser.HasDataLabels = True
    ' Excel 2013+: "Value From Cells", so labels follow later edits to the sheet
    On Error Resume Next
    ser.DataLabels.Format.TextFrame2.TextRange.InsertChartField msoChartFieldRange, _
        "='" & Replace(lblRng.Worksheet.Name, "'", "''") & "'!" & lblRng.Address, 0
    linked = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0

    With ser.DataLabels
        If linked Then
            .ShowRange = True
            .ShowValue = False
        End If
        .ShowSeriesName = False
        .ShowCategoryName = False
        .ShowLegendKey = False
        If lblPos = LP_UPRIGHT Or lblPos = LP_AUTO Then .Position = xlLabelPositionRight Else .Position = lblPos
        If lblPos = xlLabelPositionCenter Then .HorizontalAlignment = xlCenter
        .Font.Name = FONT_NAME
        .Font.Size = fs
        .Font.Bold = False
        .Font.Color = RGB(0, 0, 0)
    End With

    ' Leader lines (Excel 2013+): a label dragged away from its point keeps a
    ' thin black line back to it
    On Error Resume Next
    ser.HasLeaderLines = True
    With ser.LeaderLines.Format.Line
        .Visible = msoTrue
        .ForeColor.RGB = RGB(0, 0, 0)
        .Weight = 0.75
    End With
    On Error GoTo 0

    ' error and blank cells get no label (xgrapher skips "ActiveX VT_ERROR:"),
    ' nor does a point that isn't drawn (X or Y blank / #N/A): Excel has no
    ' position for such a label, and one that is later moved is saved with a
    ' broken position that makes Excel "repair" the workbook. On older Excel,
    ' each cell's text is copied in as a static label instead.
    For i = 1 To Application.Min(lblRng.Rows.Count, ser.Points.Count)
        v = lblRng.Cells(i, 1).Value
        If IsError(v) Then
            ser.Points(i).HasDataLabel = False
        ElseIf Len(Trim$(CStr(v))) = 0 Or _
               Not (IsNum(xRng.Cells(i, 1).Value) And IsNum(yRng.Cells(i, 1).Value)) Then
            ' linked: kept (empty, or with no point yet) so a note or value typed
            ' in later shows up by itself; never moved by the macro
            If Not linked Then ser.Points(i).HasDataLabel = False
        ElseIf Not linked Then
            ser.Points(i).DataLabel.Text = CStr(v)
        End If
    Next i
End Sub

' Axis max rounded up to a nice value with <= 6 steps (same as the bar graph's;
' each module keeps its own copy so the two never depend on each other).
Private Sub NiceScale(ByVal raw As Double, ByRef axMax As Double, ByRef axStep As Double)
    Dim e As Double, m As Variant, i As Long, s As Double, n As Long
    If raw <= 0 Then axMax = 1: axStep = 0.2: Exit Sub
    e = 10 ^ Int(Log(raw) / Log(10#))
    m = Array(0.1, 0.2, 0.25, 0.5, 1, 2, 2.5, 5, 10)
    For i = LBound(m) To UBound(m)
        s = e * m(i)
        n = -Int(-raw / s)
        If n <= 6 Then axStep = s: axMax = s * n: Exit Sub
    Next i
    axStep = e: axMax = e * (-Int(-raw / e))
End Sub

' The default figure width in points (CH_WIDTH_IN), whole pixels: the
' height, type, weights and plot margins are set for this width.
Private Function BaseW() As Double
    BaseW = Px(CH_WIDTH_IN * 72)
End Function

' Figure width in inches from the Width cell on the Buttons sheet (1-20);
' blank or not a number gives CH_WIDTH_IN.
Private Function ReadWidthIn() As Double
    Dim ws As Worksheet, v As Variant
    ReadWidthIn = CH_WIDTH_IN
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SETTINGS_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    v = SettingValue("width", WIDTH_CELL)
    If IsNum(v) Then
        If CDbl(v) > 0 Then ReadWidthIn = Application.Min(20, Application.Max(1, CDbl(v)))
    End If
End Function

' Saves the finished chart as a PNG in FIG_DIR (made if missing), named
' <sheet> <chart name>.png, at screen resolution. Silent: if it fails, no PNG
' and no message.
Private Sub SaveFigure(co As ChartObject)
    Dim fName As String, bad As Variant, su As Boolean

    fName = co.Parent.Name & " " & co.Name
    For Each bad In Array("\", "/", ":", "*", "?", Chr(34), "<", ">", "|")
        fName = Replace(fName, bad, "_")
    Next bad

    ' Excel redraws the sheet at 100 % zoom to export a chart, which shows as a
    ' zoom in / out flash; with screen updating off the flash isn't drawn
    su = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error Resume Next
    If Len(Dir(FIG_DIR, vbDirectory)) = 0 Then MkDir FIG_DIR
    co.Chart.Export Filename:=FIG_DIR & "\" & fName & ".png", FilterName:="PNG"
    On Error GoTo 0
    Application.ScreenUpdating = su
End Sub

' Column-header tags in the row below the graph tag, from column c0 to the
' right (stopping at a column that is empty from the header row to r1):
' "errorbar" = +/- Y errors, "errorbarx" = +/- X errors, "note" = point
' labels. True if any is found; then those columns are used and nothing
' right of the values is guessed.
Private Function HeaderCols(ws As Worksheet, ByVal hdrR As Long, ByVal c0 As Long, _
                            ByVal r1 As Long, ByRef hE As Long, ByRef hX As Long, _
                            ByRef hN As Long) As Boolean
    Dim c As Long, t As String
    hE = 0: hX = 0: hN = 0
    For c = c0 To c0 + 29
        t = LCase$(CellText(ws.Cells(hdrR, c).Value))
        If Len(t) = 0 Then
            If Application.CountA(ws.Range(ws.Cells(hdrR, c), ws.Cells(r1, c))) = 0 Then Exit For
        End If
        Select Case t
            Case "errorbar":  If hE = 0 Then hE = c
            Case "errorbarx": If hX = 0 Then hX = c
            Case "note":      If hN = 0 Then hN = c
        End Select
    Next c
    HeaderCols = (hE + hX + hN > 0)
End Function

' Rightmost column belonging to the graph tagged at (tagR, tagC): columns to
' the right of the tag count up to the first one that is completely empty from
' the header row down to row endR.
Private Function GraphRightCol(ws As Worksheet, ByVal tagR As Long, ByVal tagC As Long, _
                               ByVal endR As Long) As Long
    Dim c As Long
    GraphRightCol = tagC
    If endR < tagR + 1 Then endR = tagR + 1
    For c = tagC + 1 To tagC + 40
        If Application.CountA(ws.Range(ws.Cells(tagR + 1, c), ws.Cells(endR, c))) = 0 Then Exit For
        GraphRightCol = c
    Next c
End Function

' Per-graph settings typed in the data block override the Buttons sheet:
' below the graph's tag, in the tag's column, a setting's name (as the
' Buttons headings: color scheme, width, labels, label size, legend, legend
' overflow, logo position, logo width, line, marker size,
' line width), with its value in the cell to
' its left. They are read within the graph's rows (see GraphEndRow), so they
' go right below the logo row (or the data) with no empty row before them.
Private Function ReadOverrides(ws As Worksheet, ByVal tagR As Long, ByVal tagC As Long, _
                               ByVal endR As Long) As Object
    Dim d As Object, r As Long, t As String
    If tagC < 2 Then Exit Function
    Set d = CreateObject("Scripting.Dictionary")
    For r = tagR + 2 To endR
        t = LCase$(CellText(ws.Cells(r, tagC).Value))
        t = Trim$(Replace(Replace(t, "(in)", ""), "(pt)", ""))
        Select Case t
            Case "colour scheme": t = "color scheme"
            Case "label position", "label direction": t = "labels"
            Case "font size", "label font size": t = "label size"
        End Select
        Select Case t
            Case "color scheme", "width", "labels", "label size", "legend", "legend overflow", _
                 "logo position", "logo width", "line", "marker size", "line width"
                d(t) = ws.Cells(r, tagC - 1).Value
        End Select
    Next r
    Set ReadOverrides = d
End Function

' A setting's value: the graph's own override if it has one, else the
' Buttons sheet cell.
Private Function SettingValue(ByVal key As String, ByVal cellAddr As String) As Variant
    Dim ws As Worksheet
    If Not ovr Is Nothing Then
        If ovr.Exists(key) Then SettingValue = ovr(key): Exit Function
    End If
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SETTINGS_SHEET)
    If Not ws Is Nothing Then SettingValue = ws.Range(cellAddr).Value
End Function

' Round a size in points to whole screen pixels (0.75 pt at 96 dpi), so
' Excel never has to round it differently from one chart to the next.
Private Function Px(ByVal v As Double) As Double
    Px = Round(v / 0.75, 0) * 0.75
End Function

' True for a number (or numeric text); False for blank, text or an error
' value such as #N/A, which would otherwise stop the macro on "<> """.
Private Function IsNum(v As Variant) As Boolean
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbString Then
        If Len(Trim$(v)) = 0 Then Exit Function
    End If
    IsNum = IsNumeric(v)
End Function

' Cell value as trimmed text; "" for an error value.
Private Function CellText(v As Variant) As String
    If Not IsError(v) Then CellText = Trim$(CStr(v))
End Function

' F7 (Line): 0 = markers only, anything else (1, blank) = connecting lines.
' G7 (Color scheme): "stoplight", "green->red" (anything starting "green"), else standard.
' H7 (Marker Size): in points, 2-72; blank or text keeps the default size.
' I7 (Line Width): in points (0.25-10) of the connecting line and marker outline;
'     blank or text keeps the defaults.
' Missing sheet or cells fall back to lines + standard + default size.
Private Sub ReadSettings(ByRef useLine As Boolean, ByRef scheme As String, ByRef mSize As Double, _
                         ByRef lineW As Double, ByRef lblPos As Long, ByRef lblFs As Double)
    Dim ws As Worksheet, v As Variant
    useLine = True: scheme = "standard": mSize = 0: lineW = 0: lblPos = xlLabelPositionRight: lblFs = 0
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SETTINGS_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub

    v = SettingValue("line", LINE_CELL)
    If IsNum(v) Then
        If CDbl(v) = 0 Then useLine = False
    End If

    v = LCase$(CellText(SettingValue("color scheme", SCHEME_CELL)))
    If v = "stoplight" Then
        scheme = "stoplight"
    ElseIf Left$(v, 5) = "green" Then
        scheme = "gradient"
    ElseIf v = "darkening pairs" Then
        scheme = "pairs"
    ElseIf v = "pairs" Then
        scheme = "lightpairs"
    End If

    v = SettingValue("marker size", MARKER_CELL)
    If IsNum(v) Then
        mSize = Round(CDbl(v), 0)
        If mSize < 2 Then mSize = 2
        If mSize > 72 Then mSize = 72            ' Excel's marker size range
    End If

    v = SettingValue("line width", LINEW_CELL)
    If IsNum(v) Then
        lineW = CDbl(v)
        If lineW < 0.25 Then lineW = 0.25
        If lineW > 10 Then lineW = 10
    End If

    ' point-label position; "in" = centred on the point, text centred
    Select Case LCase$(CellText(SettingValue("labels", LBLPOS_CELL)))
        Case "above": lblPos = xlLabelPositionAbove
        Case "below": lblPos = xlLabelPositionBelow
        Case "left":  lblPos = xlLabelPositionLeft
        Case "in":    lblPos = xlLabelPositionCenter
        Case "upper right": lblPos = LP_UPRIGHT
        Case "auto":  lblPos = LP_AUTO
    End Select

    v = SettingValue("label size", LBLFS_CELL)
    If IsNum(v) Then
        If CDbl(v) > 0 Then lblFs = Application.Min(72, Application.Max(4, CDbl(v)))
    End If
End Sub

' One colour per series (1..n).
'   standard  - xgrapher color1 palette, repeating after 13
'   stoplight - green, yellow, red, dark red, repeating after 4
'   gradient  - hue slides from green (first series) to red (last) via yellow,
'               leaving green quickly so neighbouring series differ
'   pairs     - light blue, light red, blue, red, dark blue, dark red, repeating
'               (as the Bar Graph's darkening pairs: standard blue and red,
'               light = halfway to white, dark = 60 %); one pair (1-2 series)
'               is just the standard blue and red
'   lightpairs - ("pairs") each standard colour as a light / full pair, in the
'               standard order: light blue, blue, light red, red, gray, black,
'               ..., repeating after 26; light = halfway to white
Private Function SeriesColors(scheme As String, n As Long) As Long()
    Dim c() As Long, pal As Variant, i As Long, t As Double, hue As Double
    Dim std As Variant, k As Long

    If n < 1 Then n = 1
    ReDim c(1 To n)
    Select Case scheme
        Case "stoplight"
            pal = Array(RGB(0, 150, 0), RGB(230, 190, 0), RGB(220, 20, 20), RGB(128, 0, 0))
        Case "pairs"
            If n <= 2 Then
                pal = Array(RGB(4, 65, 215), RGB(225, 0, 21))
            Else
                pal = Array(RGB((4 + 255) \ 2, (65 + 255) \ 2, (215 + 255) \ 2), _
                            RGB((225 + 255) \ 2, (0 + 255) \ 2, (21 + 255) \ 2), _
                            RGB(4, 65, 215), RGB(225, 0, 21), _
                            RGB(4 * 0.6, 65 * 0.6, 215 * 0.6), RGB(225 * 0.6, 0, 21 * 0.6))
            End If
        Case "lightpairs"
            std = Array(RGB(4, 65, 215), RGB(225, 0, 21), RGB(20, 20, 20), RGB(23, 105, 14), _
                        RGB(5, 66, 105), RGB(140, 87, 5), RGB(115, 5, 5), RGB(50, 21, 79), _
                        RGB(36, 186, 120), RGB(184, 93, 33), RGB(237, 143, 136), _
                        RGB(224, 219, 110), RGB(157, 162, 248))
            ReDim pal(0 To 2 * (UBound(std) + 1) - 1)
            For k = 0 To UBound(std)
                pal(2 * k) = RGB(((std(k) And &HFF&) + 255) \ 2, _
                                 (((std(k) \ &H100&) And &HFF&) + 255) \ 2, _
                                 (((std(k) \ &H10000) And &HFF&) + 255) \ 2)
                pal(2 * k + 1) = std(k)
            Next k
        Case "gradient"
            For i = 1 To n
                If n > 1 Then t = (i - 1) / (n - 1) Else t = 0
                ' green half bends toward yellow (hue ~ (1-2t)^2) so the
                ' second series isn't mistaken for the first; red half linear
                If t < 0.5 Then hue = 60# + 60# * (1# - 2# * t) ^ 2 Else hue = 120# * (1# - t)
                c(i) = HsvToRgb(hue, 0.95, 0.55)
            Next i
            SeriesColors = c
            Exit Function
        Case Else
            pal = Array(RGB(4, 65, 215), RGB(225, 0, 21), RGB(20, 20, 20), RGB(23, 105, 14), _
                        RGB(5, 66, 105), RGB(140, 87, 5), RGB(115, 5, 5), RGB(50, 21, 79), _
                        RGB(36, 186, 120), RGB(184, 93, 33), RGB(237, 143, 136), _
                        RGB(224, 219, 110), RGB(157, 162, 248))
    End Select
    For i = 1 To n
        c(i) = pal((i - 1) Mod (UBound(pal) + 1))
    Next i
    SeriesColors = c
End Function

' hue in degrees (0 = red, 60 = yellow, 120 = green), s and v in 0..1
Private Function HsvToRgb(hue As Double, s As Double, v As Double) As Long
    Dim c As Double, x As Double, m As Double, r As Double, g As Double, b As Double
    c = v * s
    x = c * (1 - Abs(((hue / 60#) - 2 * Int((hue / 60#) / 2)) - 1))
    m = v - c
    Select Case hue
        Case Is < 60:  r = c: g = x: b = 0
        Case Is < 120: r = x: g = c: b = 0
        Case Else:     r = 0: g = c: b = x
    End Select
    HsvToRgb = RGB(CInt((r + m) * 255), CInt((g + m) * 255), CInt((b + m) * 255))
End Function

'--- legend placement ---------------------------------------------------
' Tries every corner (top-right, top-left, bottom-right, bottom-left) with
' 1 or 2 legend columns and keeps the one that covers no markers, point
' labels, error bars or connecting lines, preferring top-right and one
' column. If none is clear it raises the Y maximum (up to 3 major steps),
' then the X maximum (up to 2), one step at a time, and takes the first
' level where any layout is clear, so 1 and 2 columns are compared at the
' lowest axis bounds either needs. If no level clears a corner (or the
' legend is too big for the plot), the axes are put back and the legend
' goes outside the plot on the right, with the chart widened to fit it.
Private Sub PlaceLegend(ch As Chart, tws As Worksheet, ByVal W As Double, ByVal H As Double, _
                        ByVal n As Long, ByVal lineH As Double, ByVal msz As Double, _
                        ByVal fsTx As Double, ByVal useLine As Boolean, _
                        ByVal xLog As Boolean, ByVal yLog As Boolean, _
                        blkRow() As Long, rc() As Long, ByVal xC As Long, ByVal yC As Long, _
                        ByVal eC As Long, lblC() As Long, ByVal lblPos As Long, _
                        ByVal logoW As Double, ByVal logoH As Double, ByVal logoPos As String, _
                        ByRef logoCorner As Long, ByRef topBand As Double, ByRef legCorner As Long, _
                        ByRef extraW As Double, ByRef extraH As Double)
    Dim oX() As Double, oY() As Double, offL() As Double, offT() As Double
    Dim offR() As Double, offB() As Double, nO As Long
    Dim sX1() As Double, sY1() As Double, sX2() As Double, sY2() As Double, nS As Long
    Dim j As Long, r As Long, tot As Long, x As Variant, y As Variant, e As Variant
    Dim txt As String, half As Double, hasPrev As Boolean, prevX As Double, prevY As Double
    Dim tw As Double, th As Double, isL() As Boolean, lr As Long, lbX As Double, lbY As Double
    Dim gU As Boolean, gD As Boolean, gL As Boolean, gR As Boolean, xLo0 As Double, yLo0 As Double
    Dim pL As Double, pT As Double, pW As Double, pH As Double, insX As Double, insY As Double
    Dim w1 As Double, h1 As Double, eW As Double, eH As Double, padW As Double, padH As Double
    Dim i As Long, xLo As Double, xHi As Double, yLo As Double, yHi As Double
    Dim xHi0 As Double, yHi0 As Double, kMax As Long
    Dim iter As Long, k As Long, corner As Long, rws As Long, hits As Long, sc As Long
    Dim lw As Double, lh As Double, lx As Double, ly As Double
    Dim bK As Long, fK As Long, bC As Long, fC As Long, eWh As Double, gapH As Double
    Dim bSc As Long, bHits As Long, bW As Double, bH As Double, bX As Double, bY As Double
    Dim fSc As Long, fHits As Long, fW As Double, fH As Double, fX As Double, fY As Double

    Dim lgRank As Variant, cNames As Variant, yStart As Double, lgX As Double, lgY As Double
    On Error GoTo Done
    logoCorner = -1: topBand = 0

    ' obstacles: point boxes (data anchor + point offsets) and line segments
    For j = 1 To n: tot = tot + rc(j): Next j
    If tot = 0 Then Exit Sub
    ReDim oX(1 To 2 * tot): ReDim oY(1 To 2 * tot): ReDim offL(1 To 2 * tot)
    ReDim offT(1 To 2 * tot): ReDim offR(1 To 2 * tot): ReDim offB(1 To 2 * tot)
    ReDim isL(1 To 2 * tot)
    ReDim sX1(1 To 2 * tot): ReDim sY1(1 To 2 * tot): ReDim sX2(1 To 2 * tot): ReDim sY2(1 To 2 * tot)
    half = msz / 2 + 1
    For j = 1 To n
        hasPrev = False
        For r = blkRow(j) To blkRow(j) + rc(j) - 1
            x = tws.Cells(r, xC).Value: y = tws.Cells(r, yC).Value
            If IsNum(x) And IsNum(y) Then
                nO = nO + 1
                oX(nO) = CDbl(x): oY(nO) = CDbl(y)
                offL(nO) = -half: offR(nO) = half: offT(nO) = -half: offB(nO) = half
                If DO_LABELS And lblC(j) > 0 Then
                    txt = CellText(tws.Cells(r, lblC(j)).Value)
                    If Len(txt) > 0 Then
                        nO = nO + 1
                        oX(nO) = CDbl(x): oY(nO) = CDbl(y): isL(nO) = True
                        tw = Len(txt) * fsTx * 0.55: th = fsTx * 0.6
                        Select Case lblPos           ' label box around the point (pt, y down)
                            Case xlLabelPositionLeft
                                offL(nO) = -half - 4 - tw: offR(nO) = -half: offT(nO) = -th: offB(nO) = th
                            Case xlLabelPositionAbove
                                offL(nO) = -tw / 2: offR(nO) = tw / 2: offT(nO) = -half - 4 - 2 * th: offB(nO) = -half
                            Case xlLabelPositionBelow
                                offL(nO) = -tw / 2: offR(nO) = tw / 2: offT(nO) = half: offB(nO) = half + 4 + 2 * th
                            Case xlLabelPositionCenter
                                offL(nO) = -tw / 2: offR(nO) = tw / 2: offT(nO) = -th: offB(nO) = th
                            Case LP_UPRIGHT
                                offL(nO) = half / 2: offR(nO) = half / 2 + 4 + tw: offT(nO) = -half / 2 - 2 * th: offB(nO) = -half / 2
                            Case Else
                                offL(nO) = half: offR(nO) = half + 4 + tw: offT(nO) = -th: offB(nO) = th
                        End Select
                    End If
                End If
                If eC > 0 And lblC(j) <> eC Then
                    e = tws.Cells(r, eC).Value
                    If IsNum(e) Then
                        nS = nS + 1
                        sX1(nS) = CDbl(x): sY1(nS) = CDbl(y) - Abs(CDbl(e))
                        sX2(nS) = CDbl(x): sY2(nS) = CDbl(y) + Abs(CDbl(e))
                    End If
                End If
                If useLine And hasPrev Then
                    nS = nS + 1
                    sX1(nS) = prevX: sY1(nS) = prevY: sX2(nS) = CDbl(x): sY2(nS) = CDbl(y)
                End If
                prevX = CDbl(x): prevY = CDbl(y): hasPrev = True
            End If
        Next r
    Next j

    pL = Px(PA_LEFT * BaseW()): pT = Px(PA_TOP * H): pW = Px(W - (1 - PA_WIDTH) * BaseW()): pH = Px(PA_HEIGHT * H)
    insX = (PA_LEFT + PA_WIDTH - LG_RIGHT) * BaseW()
    insY = (LG_TOP - PA_TOP) * H
    ' Measure the legend as Excel lays it out on its own (one column, every
    ' entry shown) instead of estimating line heights, which clipped the
    ' last entry. IncludeInLayout = False keeps the plot area where it is.
    With ch.Legend
        .Position = xlLegendPositionRight
        .IncludeInLayout = False
    End With
    ch.Refresh                               ' let Excel lay the legend out now,
    DoEvents                                 ' not after the macro ends
    With ch.Legend
        w1 = .Width
        h1 = .Height
    End With
    If h1 < n * lineH Then h1 = n * lineH + 4     ' Excel squeezed it: fall back

    ' Size of the largest single entry (Excel 2010+), so a k-column legend is
    ' k entries wide plus the box padding, not k whole one-column legends.
    On Error Resume Next
    For i = 1 To ch.Legend.LegendEntries.Count
        If ch.Legend.LegendEntries(i).Width > eW Then eW = ch.Legend.LegendEntries(i).Width
        If ch.Legend.LegendEntries(i).Height > eH Then eH = ch.Legend.LegendEntries(i).Height
    Next i
    On Error GoTo Done
    If eW <= 0 Or eW > w1 Or eH <= 0 Or n * eH > h1 Then eW = w1: eH = h1 / n
    padW = w1 - eW
    ' The auto-sized legend can come out taller than its entries (95 pt for
    ' five 13.2 pt entries), so the box padding is capped rather than trusted.
    padH = h1 - n * eH
    If padH > 8 Then padH = 8
    If padH < 4 Then padH = 4
    ' Excel can report entries spread over a tall box (seen with other display
    ' scaling); one line of text is all an entry needs
    If eH > lineH Then eH = lineH

    ' Excel may already have wrapped a long name when it was measured: an entry
    ' is never sized narrower than its longest name on one line
    Dim estE As Double, nmLen As Long, wq As Long, hLo As Double, hHi As Double, hOne As Double
    For i = 1 To n
        nmLen = Len(ch.SeriesCollection(i).Name)
        If (lineH / LG_LINESP) * (1.6 + 0.56 * nmLen) > estE Then _
            estE = (lineH / LG_LINESP) * (1.6 + 0.56 * nmLen)
    Next i
    ' Excel's measurement is used unless it is far under the estimate (a long
    ' name already cut short); the estimate runs ~15 % wide for short names
    If eW < 0.6 * estE Then eW = estE Else eW = eW + 2

    ' Horizontal layout (used for 2 columns) spaces entries differently:
    ' measure its entry width and the step between neighbouring entries.
    eWh = eW: gapH = 12
    If n >= 2 Then
        On Error Resume Next
        ch.Legend.Position = xlLegendPositionTop
        ch.Legend.IncludeInLayout = False
        ch.Refresh
        DoEvents
        eWh = 0
        For i = 1 To ch.Legend.LegendEntries.Count
            If ch.Legend.LegendEntries(i).Width > eWh Then eWh = ch.Legend.LegendEntries(i).Width
        Next i
        If ch.Legend.LegendEntries(2).Top = ch.Legend.LegendEntries(1).Top Then
            gapH = ch.Legend.LegendEntries(2).Left - ch.Legend.LegendEntries(1).Left - eWh
        End If
        ch.Legend.Position = xlLegendPositionRight
        ch.Legend.IncludeInLayout = False
        On Error GoTo Done
        If eWh <= 0 Then eWh = eW
        ' Excel's own measure of the widest entry is exact unless it cut a long
        ' name short (then it falls well under the estimate): use it, so a
        ' 2-column legend isn't sized wider than it draws
        If eWh >= 0.6 * estE Then eWh = eWh + 2 Else eWh = estE
        If gapH < 4 Or gapH > 40 Then gapH = 12
    End If
    kMax = n: If kMax > 2 Then kMax = 2          ' 1 or 2 columns

    ' room for the point labels first (estimated boxes): an axis bound a label
    ' crosses moves out a step (x10 on a log axis), up to 8 rounds. A minimum
    ' never crosses below zero unless it already was, and no axis grows past
    ' LG_MAX_GROW times its span (log: one decade), so labels never blow the
    ' scale up; a label that still doesn't fit is left as it is.
    xLo0 = ch.Axes(xlCategory).MinimumScale: yLo0 = ch.Axes(xlValue).MinimumScale
    xHi0 = ch.Axes(xlCategory).MaximumScale: yHi0 = ch.Axes(xlValue).MaximumScale
    For lr = 1 To 8
        xLo = ch.Axes(xlCategory).MinimumScale: xHi = ch.Axes(xlCategory).MaximumScale
        yLo = ch.Axes(xlValue).MinimumScale: yHi = ch.Axes(xlValue).MaximumScale
        gU = False: gD = False: gL = False: gR = False
        For i = 1 To nO
            If isL(i) Then
                If MapV(oX(i), xLo, xHi, xLog, pL, pW, False, lbX) And _
                   MapV(oY(i), yLo, yHi, yLog, pT, pH, True, lbY) Then
                    If lbY + offT(i) < pT Then gU = True
                    If lbY + offB(i) > pT + pH Then gD = True
                    If lbX + offL(i) < pL Then gL = True
                    If lbX + offR(i) > pL + pW Then gR = True
                End If
            End If
        Next i
        If Not (gU Or gD Or gL Or gR) Then Exit For
        With ch.Axes(xlValue)
            If gU Then
                If yLog Then
                    If yHi < yHi0 * 10 Then .MaximumScale = yHi * 10
                ElseIf yHi + .MajorUnit - yLo <= LG_MAX_GROW * (yHi0 - yLo0) Then
                    .MaximumScale = yHi + .MajorUnit
                End If
            End If
            If gD Then
                If yLog Then
                    If yLo > yLo0 / 10 Then .MinimumScale = yLo / 10
                ElseIf (yLo - .MajorUnit >= 0 Or yLo0 < 0) And _
                       yHi - yLo + .MajorUnit <= LG_MAX_GROW * (yHi0 - yLo0) Then
                    .MinimumScale = yLo - .MajorUnit
                End If
            End If
        End With
        With ch.Axes(xlCategory)
            If gR Then
                If xLog Then
                    If xHi < xHi0 * 10 Then .MaximumScale = xHi * 10
                ElseIf xHi + .MajorUnit - xLo <= LG_MAX_GROW * (xHi0 - xLo0) Then
                    .MaximumScale = xHi + .MajorUnit
                End If
            End If
            If gL Then
                If xLog Then
                    If xLo > xLo0 / 10 Then .MinimumScale = xLo / 10
                ElseIf (xLo - .MajorUnit >= 0 Or xLo0 < 0) And _
                       xHi - xLo + .MajorUnit <= LG_MAX_GROW * (xHi0 - xLo0) Then
                    .MinimumScale = xLo - .MajorUnit
                End If
            End If
        End With
        If ch.Axes(xlCategory).MinimumScale = xLo And ch.Axes(xlCategory).MaximumScale = xHi And _
           ch.Axes(xlValue).MinimumScale = yLo And ch.Axes(xlValue).MaximumScale = yHi Then Exit For
    Next lr

    ' the logo next: "above" puts it over the plot (the chart grows taller);
    ' a named corner is used as given, "auto" takes the clearest corner
    ' (upper left first). For an upper corner the Y maximum is raised a step
    ' at a time (linear axis, within LG_MAX_GROW) until no data runs under it.
    If logoW > 0 Then
        If logoPos = "above" Then
            logoCorner = 5
            topBand = LG_GAP_ABOVE + logoH + LG_GAP_ABOVE
        Else
            cNames = Array("upper right", "upper left", "lower right", "lower left")
            lgRank = Array(1, 0, 3, 2)
            yStart = ch.Axes(xlValue).MaximumScale
            yLo0 = ch.Axes(xlValue).MinimumScale
            For iter = 0 To 40
                xLo = ch.Axes(xlCategory).MinimumScale: xHi = ch.Axes(xlCategory).MaximumScale
                yLo = ch.Axes(xlValue).MinimumScale: yHi = ch.Axes(xlValue).MaximumScale
                bSc = 2147483647
                For corner = 0 To 3
                    If logoPos = "auto" Or logoPos = cNames(corner) Then
                        If corner Mod 2 = 0 Then lx = pL + pW - insX - logoW Else lx = pL + insX
                        If corner < 2 Then ly = pT + insY Else ly = pT + pH - insY - logoH
                        hits = LegendHits(lx, ly, logoW, logoH, nO, oX, oY, offL, offT, offR, offB, _
                                          nS, sX1, sY1, sX2, sY2, xLo, xHi, yLo, yHi, _
                                          xLog, yLog, pL, pT, pW, pH)
                        If hits * 1000 + lgRank(corner) < bSc Then
                            bSc = hits * 1000 + lgRank(corner): bHits = hits: logoCorner = corner
                        End If
                    End If
                Next corner
                If bHits = 0 Or yLog Or Left$(logoPos, 5) = "lower" Then Exit For
                With ch.Axes(xlValue)
                    If yHi + .MajorUnit - yLo > LG_MAX_GROW * (yStart - yLo0) + .MajorUnit / 1000 Then Exit For
                    .MaximumScale = yHi + .MajorUnit
                End With
            Next iter
            If bHits > 0 Then ch.Axes(xlValue).MaximumScale = yStart    ' no clear spot: don't stretch for it
        End If
    End If
    extraH = topBand
    If logoCorner >= 0 And logoCorner <= 3 Then      ' where the logo sits, for the legend
        If logoCorner Mod 2 = 0 Then lgX = pL + pW - insX - logoW Else lgX = pL + insX
        If logoCorner < 2 Then lgY = pT + insY Else lgY = pT + pH - insY - logoH
    End If

    xHi0 = ch.Axes(xlCategory).MaximumScale
    yHi0 = ch.Axes(xlValue).MaximumScale
    If ReadLegendOff() Then legCorner = -1: Exit Sub    ' Buttons!E10 = off: no legend
    If ReadLegendForced() Then GoTo Outside             ' K7 "force ...": no corner search

    For iter = 0 To 5
        xLo = ch.Axes(xlCategory).MinimumScale: xHi = ch.Axes(xlCategory).MaximumScale
        yLo = ch.Axes(xlValue).MinimumScale: yHi = ch.Axes(xlValue).MaximumScale
        bSc = 2147483647
        For k = 1 To kMax
            rws = -Int(-n / k)
            If k = 1 Then
                lw = eW + padW
            Else                                 ' measured horizontal entries + a little slack
                lw = k * eWh + (k - 1) * gapH + padW + 4
            End If
            lh = rws * eH + padH + 1
            If lw <= pW - 2 * insX And lh <= pH - 2 * insY Then
                For corner = 0 To 3                  ' 0 TR, 1 TL, 2 BR, 3 BL
                    If corner Mod 2 = 0 Then lx = pL + pW - insX - lw Else lx = pL + insX
                    If corner < 2 Then ly = pT + insY Else ly = pT + pH - insY - lh
                    hits = LegendHits(lx, ly, lw, lh, nO, oX, oY, offL, offT, offR, offB, _
                                      nS, sX1, sY1, sX2, sY2, xLo, xHi, yLo, yHi, _
                                      xLog, yLog, pL, pT, pW, pH)
                    If corner = logoCorner Then hits = 999   ' the logo's corner
                    If logoCorner >= 0 And logoCorner <= 3 Then  ' or reaching over the logo
                        If lx < lgX + logoW + 4 And lx + lw > lgX - 4 And _
                           ly < lgY + logoH + 4 And ly + lh > lgY - 4 Then hits = 999
                    End If
                    sc = hits * 1000 + (k - 1) * 4 + corner
                    If sc < bSc Then
                        bSc = sc: bHits = hits: bK = k: bC = corner: bW = lw: bH = lh: bX = lx: bY = ly
                    End If
                Next corner
            End If
        Next k
        If bSc = 2147483647 Then GoTo Outside    ' legend too big for any layout
        If iter = 0 Then fSc = bSc: fHits = bHits: fK = bK: fC = bC: fW = bW: fH = bH: fX = bX: fY = bY
        If bHits = 0 Then Exit For

        If iter < 3 Then                          ' room at the top first
            With ch.Axes(xlValue)
                If yLog Then .MaximumScale = yHi * 10 Else .MaximumScale = yHi + .MajorUnit
            End With
        ElseIf iter < 5 Then                      ' then room at the right
            With ch.Axes(xlCategory)
                If xLog Then .MaximumScale = xHi * 10 Else .MaximumScale = xHi + .MajorUnit
            End With
        End If
    Next iter

    If bHits > 0 Then GoTo Outside              ' no corner is clear at any level

    ' A side legend keeps one column however wide it is; entries only wrap
    ' into rows (row-major: A B / C D) when the legend is laid out
    ' horizontally, so a 2-column choice is switched to top layout first.
    If bK > 1 Then
        ch.Legend.Position = xlLegendPositionTop
        ch.Legend.IncludeInLayout = False
        ch.Refresh
    End If
    With ch.Legend
        .Width = bW
        .Height = bH
        .Left = bX
        .Top = bY
    End With
    ' still wrapping (entries of uneven height): widen it, keeping its corner
    For wq = 1 To 4
        ch.Refresh
        DoEvents
        hLo = 0: hHi = 0
        On Error Resume Next
        For i = 1 To ch.Legend.LegendEntries.Count
            hOne = ch.Legend.LegendEntries(i).Height
            If hLo = 0 Or hOne < hLo Then hLo = hOne
            If hOne > hHi Then hHi = hOne
        Next i
        On Error GoTo Done
        If hLo <= 0 Or hHi < hLo * 1.5 Then Exit For
        bW = bW * 1.15
        If bC Mod 2 = 0 Then bX = pL + pW - insX - bW
        ch.Legend.Width = bW
        ch.Legend.Left = bX
    Next wq
    ' then pull a one-column legend in 4 % at a time while no name wraps, for
    ' a snug box (a 2-column one would reflow into one column instead)
    For wq = 1 To IIf(bK = 1 And n > 1, 10, 0)   ' (a lone entry is cut short, not wrapped)
        ' a lone entry is cut short ("Flex...") instead of wrapping, which the
        ' wrap check can't see: never pull in past most of its estimated width
        If bW * 0.96 < estE * 0.9 + padW Then Exit For
        ch.Legend.Width = bW * 0.96
        If bC Mod 2 = 0 Then ch.Legend.Left = pL + pW - insX - bW * 0.96
        ch.Refresh
        DoEvents
        hLo = 0: hHi = 0
        On Error Resume Next
        For i = 1 To ch.Legend.LegendEntries.Count
            hOne = ch.Legend.LegendEntries(i).Height
            If hLo = 0 Or hOne < hLo Then hLo = hOne
            If hOne > hHi Then hHi = hOne
        Next i
        On Error GoTo Done
        If hLo <= 0 Or hHi >= hLo * 1.5 Or Abs(ch.Legend.Width - bW * 0.96) > 1 Then
            ch.Legend.Width = bW                 ' that wrapped (or Excel refused): back
            ch.Legend.Left = bX
            Exit For
        End If
        bW = bW * 0.96
        If bC Mod 2 = 0 Then bX = pL + pW - insX - bW
    Next wq

    legCorner = bC                           ' final alignment: AnchorLegend
    Exit Sub

Outside:
    ' Too many entries, or no clear corner: the legend goes outside the plot,
    ' above it (Buttons!F10 = above / force above) or on the right (the chart
    ' is widened for it, and made taller if needed), sized from the longest
    ' series name so names stay on one line.
    Dim fs As Double, maxLen As Long, nm As String, perRow As Long
    ch.Axes(xlCategory).MaximumScale = xHi0
    ch.Axes(xlValue).MaximumScale = yHi0

    If ReadLegendAbove() Then
        ' entries in rows as wide as the plot; the chart grows taller by the
        ' legend's height and the plot moves down by the same amount
        perRow = Int((pW - padW - 4 + gapH) / (eWh + gapH))
        If perRow < 1 Then perRow = 1
        If perRow > n Then perRow = n
        rws = -Int(-n / perRow)
        lw = perRow * eWh + (perRow - 1) * gapH + padW + 4
        lh = rws * eH + padH + 1
        If LG_GAP_ABOVE + lh + LG_GAP_ABOVE > topBand Then topBand = LG_GAP_ABOVE + lh + LG_GAP_ABOVE
        extraH = topBand
        ch.Parent.Height = H + Px(extraH)
        For j = 1 To 2
            With ch.PlotArea
                .InsideLeft = pL: .InsideTop = pT + Px(extraH): .InsideWidth = pW: .InsideHeight = pH
            End With
        Next j
        With ch.Legend
            .Position = xlLegendPositionTop
            .IncludeInLayout = False
            .Width = lw
            .Height = lh
            .Left = pL + (pW - lw) / 2
            If logoCorner = 5 And .Left < pL + logoW + 12 Then .Left = pL + logoW + 12
            .Top = pT + Px(extraH) - lh - LG_GAP_ABOVE
        End With
        legCorner = 5
        Exit Sub
    End If
    fs = lineH / LG_LINESP
    For j = 1 To ch.SeriesCollection.Count
        nm = ch.SeriesCollection(j).Name
        If Len(nm) > maxLen Then maxLen = Len(nm)
    Next j
    lw = 30 + maxLen * fs * 0.64          ' Arial with capitals and digits runs ~0.6 em a character
    lh = n * fs * LG_LINESP + 12              ' a full line per entry, plus box padding
    extraW = lw + 24
    extraH = topBand
    If pT + lh + 8 > H Then extraH = topBand + pT + lh + 8 - H

    ' widen the chart FIRST: Excel caps a legend's width to the chart it is
    ' in, which wrapped long names and left the widened chart half empty
    ch.Parent.Width = W + extraW
    ch.Parent.Height = H + extraH
    For j = 1 To 2
        With ch.PlotArea
            .InsideLeft = pL: .InsideTop = pT + Px(topBand): .InsideWidth = pW: .InsideHeight = pH
        End With
    Next j
    With ch.Legend
        .Position = xlLegendPositionRight
        .IncludeInLayout = False
        .Left = pL + pW + 18                  ' beside the plot before sizing it
        .Top = pT
        .Width = lw
        .Height = lh
    End With

    ' Excel may still give the legend less width than asked and wrap long
    ' names (a wrapped entry is taller than the rest): widen and re-check
    Dim wrapTry As Long, hMinE As Double, hMaxE As Double, hEnt As Double
    For wrapTry = 1 To 4
        ch.Refresh
        DoEvents
        hMinE = 0: hMaxE = 0
        On Error Resume Next
        For j = 1 To ch.Legend.LegendEntries.Count
            hEnt = ch.Legend.LegendEntries(j).Height
            If hMinE = 0 Or hEnt < hMinE Then hMinE = hEnt
            If hEnt > hMaxE Then hMaxE = hEnt
        Next j
        On Error GoTo Done
        If hMinE <= 0 Or hMaxE < hMinE * 1.5 Then Exit For   ' nothing wrapped
        lw = lw * 1.15
        extraW = lw + 24
        ch.Parent.Width = W + extraW
        With ch.Legend
            .Left = pL + pW + 18
            .Width = lw
            .Height = lh
        End With
    Next wrapTry
    legCorner = 4
Done:
End Sub

' Number of obstacles the legend box (plus a 2 pt margin) would cover.
Private Function LegendHits(ByVal lx As Double, ByVal ly As Double, ByVal lw As Double, _
                            ByVal lh As Double, ByVal nO As Long, oX() As Double, oY() As Double, _
                            offL() As Double, offT() As Double, offR() As Double, offB() As Double, _
                            ByVal nS As Long, sX1() As Double, sY1() As Double, _
                            sX2() As Double, sY2() As Double, _
                            ByVal xLo As Double, ByVal xHi As Double, _
                            ByVal yLo As Double, ByVal yHi As Double, _
                            ByVal xLog As Boolean, ByVal yLog As Boolean, _
                            ByVal pL As Double, ByVal pT As Double, _
                            ByVal pW As Double, ByVal pH As Double) As Long
    Const PAD As Double = 2
    Dim i As Long, m As Long, p1x As Double, p1y As Double, p2x As Double, p2y As Double
    Dim qx As Double, qy As Double, x0 As Double, x1 As Double, y0 As Double, y1 As Double

    x0 = lx - PAD: x1 = lx + lw + PAD: y0 = ly - PAD: y1 = ly + lh + PAD
    For i = 1 To nO
        If MapV(oX(i), xLo, xHi, xLog, pL, pW, False, p1x) And _
           MapV(oY(i), yLo, yHi, yLog, pT, pH, True, p1y) Then
            If p1x + offR(i) > x0 And p1x + offL(i) < x1 And p1y + offB(i) > y0 And p1y + offT(i) < y1 Then
                LegendHits = LegendHits + 1
            End If
        End If
    Next i
    For i = 1 To nS
        If MapV(sX1(i), xLo, xHi, xLog, pL, pW, False, p1x) And _
           MapV(sY1(i), yLo, yHi, yLog, pT, pH, True, p1y) And _
           MapV(sX2(i), xLo, xHi, xLog, pL, pW, False, p2x) And _
           MapV(sY2(i), yLo, yHi, yLog, pT, pH, True, p2y) Then
            For m = 0 To 20
                qx = p1x + (p2x - p1x) * m / 20: qy = p1y + (p2y - p1y) * m / 20
                If qx > x0 And qx < x1 And qy > y0 And qy < y1 Then
                    LegendHits = LegendHits + 1
                    Exit For
                End If
            Next m
        End If
    Next i
End Function

' Data value -> chart position along one axis (flip for Y, which grows
' downward on screen). False for values the axis can't show.
Private Function MapV(ByVal v As Double, ByVal lo As Double, ByVal hi As Double, _
                      ByVal isLog As Boolean, ByVal p0 As Double, ByVal span As Double, _
                      ByVal flip As Boolean, ByRef outP As Double) As Boolean
    Dim f As Double
    If isLog Then
        If v <= 0 Or lo <= 0 Or hi <= lo Then Exit Function
        f = (Log(v) - Log(lo)) / (Log(hi) - Log(lo))
    Else
        If hi <= lo Then Exit Function
        f = (v - lo) / (hi - lo)
    End If
    If flip Then outP = p0 + (1 - f) * span Else outP = p0 + f * span
    MapV = True
End Function

' Axis bounds fitted to lo..hi: the smallest step of 1, 2, 2.5 or 5 x 10^n
' that spans the data in at most 6 steps, with the bounds on whole steps.
' For non-negative data the minimum drops to 0 when that stretches the
' axis by no more than a quarter of its span; otherwise it stays near the
' data (e.g. 0.33..0.55 -> 0.30..0.55, but 0.05..0.55 -> 0..0.6).
Private Sub NiceRange(ByVal lo As Double, ByVal hi As Double, ByRef axMin As Double, _
                      ByRef axMax As Double, ByRef axStep As Double)
    Dim span As Double, e As Double, m As Variant, i As Long, s As Double
    Dim a As Double, b As Double

    If hi < lo Then a = lo: lo = hi: hi = a
    span = hi - lo
    If span <= 0 Then span = Abs(hi)
    If span <= 0 Then span = 1
    e = 10 ^ Int(Log(span) / Log(10#))
    m = Array(0.1, 0.2, 0.25, 0.5, 1, 2, 2.5, 5, 10, 20)
    For i = LBound(m) To UBound(m)
        s = e * m(i)
        a = s * Int(lo / s + 0.000000001)          ' floor to a whole step
        b = -s * Int(-(hi / s) + 0.000000001)      ' ceiling to a whole step
        If b <= a Then b = a + s
        If (b - a) / s <= 6.000000001 Then Exit For
    Next i

    If lo >= 0 And a > 0 And a <= 0.25 * (b - a) Then
        NiceRange 0, hi, axMin, axMax, axStep
        Exit Sub
    End If
    axMin = Round(a, 12): axMax = Round(b, 12): axStep = Round(s, 12)
End Sub

' "upper right" point labels: Excel has no such position, so each label is
' drawn to the right of its point and then nudged up by 40 % of its height,
' as little as reads as upper right. Excel draws a leader line only for a
' label moved well away from its own spot, so these stay without one, while
' a label later dragged away by hand still gets one (leader lines stay on).
Private Sub RaiseLabels(ch As Chart, tws As Worksheet, ByVal n As Long, blkRow() As Long, _
                        rc() As Long, ByVal xC As Long, ByVal yC As Long, lblC() As Long)
    Dim j As Long, i As Long
    On Error Resume Next
    ch.Refresh
    DoEvents
    For j = 1 To n
        If lblC(j) > 0 Then
            For i = 1 To ch.SeriesCollection(j).Points.Count
                If ch.SeriesCollection(j).Points(i).HasDataLabel And i <= rc(j) And _
                   LabelReady(tws, blkRow(j) + i - 1, xC, yC, lblC(j)) Then
                    With ch.SeriesCollection(j).Points(i).DataLabel
                        .Position = xlLabelPositionRight
                        If OkPos(.Top) And OkPos(.Height) Then .Top = .Top - .Height * 0.4
                    End With
                End If
            Next i
        End If
    Next j
End Sub

' J7 = auto: places every point label where it collides least: each label
' tries upper right, right, upper left, above, lower right, below, left and
' lower left of its point, in that order, and takes the first spot
' that touches no other label, marker, connecting line, legend, logo or plot
' edge (or, failing that, the spot that touches least). Labels are placed one
' after another, each avoiding those already placed. Leader lines are turned
' off, as every label now sits right next to its point.
Private Sub ArrangeLabels(ch As Chart, tws As Worksheet, ByVal n As Long, blkRow() As Long, _
                          rc() As Long, ByVal xC As Long, ByVal yC As Long, lblC() As Long, _
                          ByVal msz As Double, ByVal useLine As Boolean, _
                          ByVal xLog As Boolean, ByVal yLog As Boolean)
    Dim pL As Double, pT As Double, pW As Double, pH As Double
    Dim xLo As Double, xHi As Double, yLo As Double, yHi As Double
    Dim ptX() As Double, ptY() As Double, ptS() As Long, nP As Long, tot As Long
    Dim bxL() As Double, bxT() As Double, bxR() As Double, bxB() As Double, nBx As Long
    Dim j As Long, i As Long, k As Long, m As Long, x As Variant, y As Variant
    Dim ptx0 As Double, pty0 As Double, w As Double, h As Double, g As Double, gd As Double
    Dim cand As Variant, cx As Double, cy As Double, sc As Double, bestSc As Double
    Dim bestX As Double, bestY As Double, qx As Double, qy As Double, ov As Double
    Dim dl As DataLabel, shp As Shape, dOwn As Double

    On Error Resume Next
    ch.Refresh
    DoEvents
    pL = ch.PlotArea.InsideLeft: pT = ch.PlotArea.InsideTop
    pW = ch.PlotArea.InsideWidth: pH = ch.PlotArea.InsideHeight
    xLo = ch.Axes(xlCategory).MinimumScale: xHi = ch.Axes(xlCategory).MaximumScale
    yLo = ch.Axes(xlValue).MinimumScale: yHi = ch.Axes(xlValue).MaximumScale
    ' gaps from the point's centre to the label box: the box has ~3 pt of
    ' empty margin round its text, so the text ends up just off the marker
    g = msz / 2 - 2: If g < 1 Then g = 1          ' beside, above, below
    gd = msz * 0.3                                ' diagonal: box corner just off the round marker

    ' every point on screen, with its series (for the connecting lines)
    For j = 1 To n: tot = tot + rc(j): Next j
    If tot = 0 Then Exit Sub
    ReDim ptX(1 To tot): ReDim ptY(1 To tot): ReDim ptS(1 To tot)
    For j = 1 To n
        For i = 0 To rc(j) - 1
            x = tws.Cells(blkRow(j) + i, xC).Value: y = tws.Cells(blkRow(j) + i, yC).Value
            If IsNum(x) And IsNum(y) Then
                If MapV(CDbl(x), xLo, xHi, xLog, pL, pW, False, ptx0) And _
                   MapV(CDbl(y), yLo, yHi, yLog, pT, pH, True, pty0) Then
                    nP = nP + 1: ptX(nP) = ptx0: ptY(nP) = pty0: ptS(nP) = j
                End If
            End If
        Next i
    Next j

    ' fixed obstacles: legend and logo; placed labels are added as we go
    ReDim bxL(1 To tot + 2): ReDim bxT(1 To tot + 2): ReDim bxR(1 To tot + 2): ReDim bxB(1 To tot + 2)
    If ch.HasLegend Then
        nBx = nBx + 1
        bxL(nBx) = ch.Legend.Left: bxT(nBx) = ch.Legend.Top
        bxR(nBx) = bxL(nBx) + ch.Legend.Width: bxB(nBx) = bxT(nBx) + ch.Legend.Height
    End If
    Set shp = Nothing
    Set shp = ch.Shapes("Logo")
    If Not shp Is Nothing Then
        nBx = nBx + 1
        bxL(nBx) = shp.Left: bxT(nBx) = shp.Top: bxR(nBx) = shp.Left + shp.Width: bxB(nBx) = shp.Top + shp.Height
    End If

    cand = Array(0, 1, 2, 3, 4, 5, 6, 7)          ' order of spots tried

    For j = 1 To n
        If lblC(j) > 0 Then
            ch.SeriesCollection(j).HasLeaderLines = False
            For i = 1 To ch.SeriesCollection(j).Points.Count
                If ch.SeriesCollection(j).Points(i).HasDataLabel And i <= rc(j) And _
                   LabelReady(tws, blkRow(j) + i - 1, xC, yC, lblC(j)) Then
                    x = tws.Cells(blkRow(j) + i - 1, xC).Value: y = tws.Cells(blkRow(j) + i - 1, yC).Value
                    If IsNum(x) And IsNum(y) Then
                        If MapV(CDbl(x), xLo, xHi, xLog, pL, pW, False, ptx0) And _
                           MapV(CDbl(y), yLo, yHi, yLog, pT, pH, True, pty0) Then
                            Set dl = ch.SeriesCollection(j).Points(i).DataLabel
                            w = dl.Width: h = dl.Height
                            If Not (OkPos(w) And OkPos(h) And w > 0 And h > 0) Then GoTo NextLabel
                            bestSc = -1
                            For k = 0 To 7
                                Select Case cand(k)
                                    Case 0: cx = ptx0 + gd: cy = pty0 - gd - h           ' upper right
                                    Case 1: cx = ptx0 + g: cy = pty0 - h / 2            ' right
                                    Case 2: cx = ptx0 - gd - w: cy = pty0 - gd - h       ' upper left
                                    Case 3: cx = ptx0 - w / 2: cy = pty0 - g - h        ' above
                                    Case 4: cx = ptx0 + gd: cy = pty0 + gd               ' lower right
                                    Case 5: cx = ptx0 - w / 2: cy = pty0 + g            ' below
                                    Case 6: cx = ptx0 - g - w: cy = pty0 - h / 2        ' left
                                    Case 7: cx = ptx0 - gd - w: cy = pty0 + gd           ' lower left
                                End Select
                                sc = 0
                                ' outside the plot box
                                If cx < pL Then sc = sc + (pL - cx) * h
                                If cx + w > pL + pW Then sc = sc + (cx + w - pL - pW) * h
                                If cy < pT Then sc = sc + (pT - cy) * w
                                If cy + h > pT + pH Then sc = sc + (cy + h - pT - pH) * w
                                ' legend, logo and labels already placed
                                For m = 1 To nBx
                                    ov = Overlap(cx, cy, cx + w, cy + h, bxL(m), bxT(m), bxR(m), bxB(m))
                                    sc = sc + ov
                                Next m
                                ' ambiguity: another point at least as near the label's text
                                ' as its own point reads as that point's label
                                dOwn = BoxDist(cx + 3, cy + 3, cx + w - 3, cy + h - 3, ptx0, pty0)
                                For m = 1 To nP
                                    If Abs(ptX(m) - ptx0) > 0.5 Or Abs(ptY(m) - pty0) > 0.5 Then
                                        If BoxDist(cx + 3, cy + 3, cx + w - 3, cy + h - 3, ptX(m), ptY(m)) < dOwn + 2 Then sc = sc + 300
                                    End If
                                Next m
                                ' markers
                                For m = 1 To nP
                                    ' (a box inside the round marker, so a label's margin may graze it)
                                    sc = sc + Overlap(cx + 3, cy + 3, cx + w - 3, cy + h - 3, ptX(m) - msz / 3, ptY(m) - msz / 3, _
                                                      ptX(m) + msz / 3, ptY(m) + msz / 3)
                                Next m
                                ' connecting lines (sampled)
                                If useLine Then
                                    For m = 1 To nP - 1
                                        If ptS(m) = ptS(m + 1) Then
                                            For ov = 0 To 1 Step 0.1
                                                qx = ptX(m) + (ptX(m + 1) - ptX(m)) * ov
                                                qy = ptY(m) + (ptY(m + 1) - ptY(m)) * ov
                                                If qx > cx And qx < cx + w And qy > cy And qy < cy + h Then sc = sc + 20
                                            Next ov
                                        End If
                                    Next m
                                End If
                                If bestSc < 0 Or sc < bestSc Then bestSc = sc: bestX = cx: bestY = cy
                                If sc = 0 Then Exit For
                            Next k
                            If OkPos(bestX) And OkPos(bestY) Then dl.Left = bestX: dl.Top = bestY
                            nBx = nBx + 1
                            If nBx > UBound(bxL) Then
                                ReDim Preserve bxL(1 To nBx): ReDim Preserve bxT(1 To nBx)
                                ReDim Preserve bxR(1 To nBx): ReDim Preserve bxB(1 To nBx)
                            End If
                            bxL(nBx) = bestX: bxT(nBx) = bestY: bxR(nBx) = bestX + w: bxB(nBx) = bestY + h
                        End If
                    End If
                End If
NextLabel:
            Next i
        End If
    Next j
End Sub

' True if the label in row r may be moved: its note isn't empty and its point
' is drawn (X and Y are numbers). Empty or pointless labels stay where Excel
' puts them.
Private Function LabelReady(ws As Worksheet, ByVal r As Long, ByVal xC As Long, _
                            ByVal yC As Long, ByVal lC As Long) As Boolean
    If Len(CellText(ws.Cells(r, lC).Value)) = 0 Then Exit Function
    LabelReady = IsNum(ws.Cells(r, xC).Value) And IsNum(ws.Cells(r, yC).Value)
End Function

' True for an ordinary number: False for the "not a number" Excel can report
' for a label it has no position for (writing that back damages the file).
Private Function OkPos(ByVal v As Double) As Boolean
    OkPos = (v > -1E+30 And v < 1E+30)
End Function

' Distance (pt) from a point to a box given as left, top, right, bottom (0 inside).
Private Function BoxDist(ByVal bL As Double, ByVal bT As Double, ByVal bR As Double, ByVal bB As Double, _
                         ByVal x As Double, ByVal y As Double) As Double
    Dim dx As Double, dy As Double
    If x < bL Then
        dx = bL - x
    ElseIf x > bR Then
        dx = x - bR
    End If
    If y < bT Then
        dy = bT - y
    ElseIf y > bB Then
        dy = y - bB
    End If
    BoxDist = Sqr(dx * dx + dy * dy)
End Function

' Area (pt^2) shared by two boxes given as left, top, right, bottom.
Private Function Overlap(ByVal aL As Double, ByVal aT As Double, ByVal aR As Double, ByVal aB As Double, _
                         ByVal bL As Double, ByVal bT As Double, ByVal bR As Double, ByVal bB As Double) As Double
    Dim w As Double, h As Double
    w = Application.Min(aR, bR) - Application.Max(aL, bL)
    h = Application.Min(aB, bB) - Application.Max(aT, bT)
    If w > 0 And h > 0 Then Overlap = w * h
End Function

' Last row of the graph whose tag is at (tagR, tagC): walking down from the
' header row, the graph ends before two rows in a row that are completely
' empty from the name column (one left of the tag) to the last header column,
' before another graph tag in the tag's column, or at row stopR - 1.
Private Function GraphEndRow(ws As Worksheet, ByVal tagR As Long, ByVal tagC As Long, _
                             ByVal stopR As Long) As Long
    Dim hdrR As Long, c0 As Long, lastC As Long, r As Long, t As String
    hdrR = tagR + 1
    c0 = tagC - 1: If c0 < 1 Then c0 = 1
    lastC = tagC
    Do While Len(CellText(ws.Cells(hdrR, lastC + 1).Value)) > 0 And lastC < tagC + 40
        lastC = lastC + 1
    Loop
    GraphEndRow = stopR - 1
    For r = hdrR + 1 To stopR - 1
        t = LCase$(CellText(ws.Cells(r, tagC).Value))
        If t = "bargraph" Or Left$(t, 5) = "graph" Then GraphEndRow = r - 1: Exit Function
        If Application.CountA(ws.Range(ws.Cells(r, c0), ws.Cells(r, lastC))) = 0 Then
            If r < stopR - 1 Then
                If Application.CountA(ws.Range(ws.Cells(r + 1, c0), ws.Cells(r + 1, lastC))) = 0 Then
                    GraphEndRow = r - 1: Exit Function
                End If
            End If
        End If
    Next r
End Function

' The logo named next to a "logo" tag in column tagC within the graph's rows
' (see GraphEndRow), so at most one empty row may come before it.
Private Function FindLogoName(ws As Worksheet, ByVal tagR As Long, ByVal tagC As Long, _
                              ByVal stopR As Long) As String
    Dim r As Long, endR As Long
    If tagC < 2 Then Exit Function
    endR = GraphEndRow(ws, tagR, tagC, stopR)
    For r = tagR + 2 To endR
        If LCase$(CellText(ws.Cells(r, tagC).Value)) = "logo" Then
            FindLogoName = CellText(ws.Cells(r, tagC - 1).Value)
            Exit Function
        End If
    Next r
End Function

' Legend from Buttons!E10: "off" draws none (ReadLegendOff); overflow from Buttons!F10: "above" puts a legend that fits no corner
' above the plot; anything else (right, blank) puts it to the right.
Private Function ReadLegendOff() As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SETTINGS_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    ReadLegendOff = (LCase$(CellText(SettingValue("legend", LEGOFF_CELL))) = "off")
End Function

Private Function ReadLegendAbove() As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SETTINGS_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    Select Case LCase$(CellText(SettingValue("legend overflow", LEGOVER_CELL)))
        Case "above", "force above": ReadLegendAbove = True
    End Select
End Function

' Buttons!F10 "force right" / "force above": the legend goes outside the plot
' straight away, without trying the corners.
Private Function ReadLegendForced() As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SETTINGS_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    ReadLegendForced = (Left$(LCase$(CellText(SettingValue("legend overflow", LEGOVER_CELL))), 6) = "force ")
End Function

' Logo position from Buttons!G10: auto (also blank / anything else), upper
' left, upper right, lower left, lower right or above.
Private Function ReadLogoPos() As String
    Dim ws As Worksheet, v As String
    ReadLogoPos = "auto"
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SETTINGS_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    v = LCase$(CellText(SettingValue("logo position", LOGOPOS_CELL)))
    Select Case v
        Case "upper left", "upper right", "lower left", "lower right", "above": ReadLogoPos = v
    End Select
End Function

' Logo width from Buttons!H10 in inches (0.25-10); blank or not a number
' gives LOGO_W.
Private Function ReadLogoWidth() As Double
    Dim ws As Worksheet, v As Variant
    ReadLogoWidth = LOGO_W
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SETTINGS_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    v = SettingValue("logo width", LOGOW_CELL)
    If IsNum(v) Then
        If CDbl(v) > 0 Then ReadLogoWidth = Application.Min(720, Application.Max(18, CDbl(v) * 72))
    End If
End Function

' The logo picture LOGO_DIR\<name>.png / .jpg / .jpeg / .gif / .bmp, put in the
' chart as wide as Buttons!H10 says (LOGO_W if blank), in its own proportions. Nothing if no such file.
Private Function AddLogo(ch As Chart, ByVal nm As String) As Shape
    Dim ext As Variant, f As String, img As Object, pic As Object, asp As Double, lw As Double
    For Each ext In Array(".png", ".jpg", ".jpeg", ".gif", ".bmp", ".svg")
        If Len(Dir(LOGO_DIR & "\" & nm & ext)) > 0 Then f = LOGO_DIR & "\" & nm & ext: Exit For
    Next ext
    If Len(f) = 0 Then
        MsgBox "No logo file named '" & nm & "' (.png / .jpg / .svg) in" & vbCrLf & LOGO_DIR, vbExclamation
        Exit Function
    End If
    On Error Resume Next
    ' the picture's own proportions, from the file: WIA reads PNG / JPG / GIF /
    ' BMP sizes; LoadPicture (JPG / GIF / BMP) is the fallback
    asp = 0
    If LCase$(Right$(f, 4)) = ".svg" Then asp = SvgAspect(f)   ' a drawing: its size is in its text
    If asp <= 0 Then Set img = CreateObject("WIA.ImageFile")
    If Not img Is Nothing Then
        img.LoadFile f
        If img.Width > 0 Then asp = img.Height / img.Width
    End If
    If asp <= 0 Then
        Set pic = LoadPicture(f)
        If Not pic Is Nothing Then
            If pic.Width > 0 Then asp = pic.Height / pic.Width
        End If
    End If
    If asp <= 0 Then asp = 0.6
    ' a plain rectangle filled with the picture: a picture object placed in a
    ' chart (Chart.Shapes.AddPicture) can be saved in a form Excel later
    ' reports as damaged ("Repaired Records: Drawing ... (Drawing shape)")
    lw = ReadLogoWidth()
    Set AddLogo = ch.Shapes.AddShape(msoShapeRectangle, 0, 0, lw, lw * asp)
    If AddLogo Is Nothing Then Exit Function
    Err.Clear
    With AddLogo
        .Line.Visible = msoFalse
        .Fill.Visible = msoTrue
        .Fill.UserPicture f
        .LockAspectRatio = msoTrue
        .Name = "Logo"
    End With
    If Err.Number <> 0 Then
        ' this Excel can't fill a shape with the file (an .svg on some
        ' versions): place it as a picture at its final size instead
        AddLogo.Delete
        Set AddLogo = Nothing
        Err.Clear
        Set AddLogo = ch.Shapes.AddPicture(f, msoFalse, msoTrue, 0, 0, lw, lw * asp)
        If Not AddLogo Is Nothing Then AddLogo.LockAspectRatio = msoTrue: AddLogo.Name = "Logo"
    End If
End Function

' Height / width of an .svg drawing, from its viewBox (or its width and
' height attributes); 0 if neither can be read.
Private Function SvgAspect(ByVal f As String) As Double
    Dim ff As Integer, txt As String, i As Long, j As Long, p() As String
    Dim w As Double, h As Double
    On Error GoTo Fail
    ff = FreeFile
    Open f For Input As #ff
    txt = Input$(Application.Min(LOF(ff), 4000), ff)
    Close #ff
    i = InStr(1, txt, "viewBox=", vbTextCompare)
    If i > 0 Then
        i = i + 9: j = InStr(i, txt, Mid$(txt, i - 1, 1))
        p = Split(Application.Trim(Replace(Mid$(txt, i, j - i), ",", " ")), " ")
        If UBound(p) >= 3 Then w = Val(p(2)): h = Val(p(3))
    End If
    If w <= 0 Or h <= 0 Then w = SvgAttr(txt, "width"): h = SvgAttr(txt, "height")
    If w > 0 And h > 0 Then SvgAspect = h / w
    Exit Function
Fail:
    On Error Resume Next
    Close #ff
End Function

' A number attribute (width="120px" -> 120) from the <svg ...> tag text.
Private Function SvgAttr(ByVal txt As String, ByVal nm As String) As Double
    Dim i As Long, k As Long
    k = InStr(1, txt, "<svg", vbTextCompare)
    If k = 0 Then Exit Function
    i = InStr(k, txt, " " & nm & "=", vbTextCompare)
    If i = 0 Then Exit Function
    SvgAttr = Val(Mid$(txt, i + Len(nm) + 3))
End Function

' Puts the logo in its corner of the plot box as finally drawn (inset like
' the legend), or above the plot at its left edge (corner 5).
Private Sub AnchorLogo(ch As Chart, shp As Shape, ByVal corner As Long, ByVal H As Double, _
                       ByVal lgW As Double, ByVal lgH As Double, Optional ByVal legCorner As Long = 0)
    Dim insX As Double, insY As Double
    On Error Resume Next
    ' shapes in a chart stretch with it when the chart is resized (as for an
    ' outside legend), so the logo gets its own size back first
    shp.LockAspectRatio = msoFalse
    shp.Width = lgW
    shp.Height = lgH
    shp.LockAspectRatio = msoTrue
    insX = (PA_LEFT + PA_WIDTH - LG_RIGHT) * BaseW()
    insY = (LG_TOP - PA_TOP) * H
    With ch.PlotArea
        If corner = 5 Then
            shp.Left = .InsideLeft
            shp.Top = .InsideTop - shp.Height - LG_GAP_ABOVE
            If legCorner = 5 Then
                If ch.Legend.Left < shp.Left + shp.Width + 12 Then ch.Legend.Left = shp.Left + shp.Width + 12
            End If
        ElseIf corner >= 0 Then
            If corner Mod 2 = 0 Then shp.Left = .InsideLeft + .InsideWidth - insX - shp.Width _
                                Else shp.Left = .InsideLeft + insX
            If corner < 2 Then shp.Top = .InsideTop + insY _
                          Else shp.Top = .InsideTop + .InsideHeight - insY - shp.Height
        End If
    End With
End Sub

' Makes the legend tall enough for all its rows: Excel quietly leaves out
' entries that don't fit (as when a 2-column legend gets fewer rows than it
' needs), so the rows are counted from the entries per row and the height
' raised to hold them all.
Private Sub FitLegendHeight(ch As Chart)
    Dim n As Long, i As Long, perRow As Long, rws As Long, top1 As Double, eh As Double, need As Double
    On Error Resume Next
    ch.Refresh
    DoEvents
    n = ch.Legend.LegendEntries.Count
    If n < 2 Then Exit Sub
    top1 = ch.Legend.LegendEntries(1).Top
    ' entries per row: those after the first on its row, each further right
    ' (an entry Excel left out can report the first row's position)
    perRow = 1
    For i = 2 To n
        If Abs(ch.Legend.LegendEntries(i).Top - top1) < 1 And _
           ch.Legend.LegendEntries(i).Left > ch.Legend.LegendEntries(i - 1).Left + 1 Then
            perRow = perRow + 1
        Else
            Exit For
        End If
    Next i
    For i = 1 To n
        If ch.Legend.LegendEntries(i).Height > eh Then eh = ch.Legend.LegendEntries(i).Height
    Next i
    If perRow < 1 Or eh <= 0 Then Exit Sub
    rws = -Int(-n / perRow)
    need = rws * eh + 6
    If ch.Legend.Height < need Then ch.Legend.Height = need
End Sub

' Align the legend to its corner of the plot box as finally drawn, using the
' size Excel actually gave it (a horizontal legend can come out wider than
' asked, which left it hanging past the plot's right edge).
' corner: 0 top-right, 1 top-left, 2 bottom-right, 3 bottom-left, 4 outside right.
Private Sub AnchorLegend(ch As Chart, ByVal corner As Long, ByVal W As Double, ByVal H As Double, _
                         Optional ByVal topShift As Double = 0)
    Dim insX As Double, insY As Double, p As Long
    On Error Resume Next
    ch.Refresh
    DoEvents
    insX = (PA_LEFT + PA_WIDTH - LG_RIGHT) * BaseW()
    insY = (LG_TOP - PA_TOP) * H
    ' a chart widened for an outside legend can rescale the plot: put it back
    ' Excel can adjust one side of the plot box when another is set, so it is
    ' set until it reads back as asked (every chart gets the same plot box)
    For p = 1 To 4
        With ch.PlotArea
            .InsideLeft = Px(PA_LEFT * BaseW())
            .InsideTop = Px(PA_TOP * H) + topShift
            .InsideWidth = Px(W - (1 - PA_WIDTH) * BaseW())
            .InsideHeight = Px(PA_HEIGHT * H)
        End With
        If Abs(ch.PlotArea.InsideLeft - Px(PA_LEFT * BaseW())) < 0.4 And _
           Abs(ch.PlotArea.InsideTop - Px(PA_TOP * H) - topShift) < 0.4 And _
           Abs(ch.PlotArea.InsideWidth - Px(W - (1 - PA_WIDTH) * BaseW())) < 0.4 And _
           Abs(ch.PlotArea.InsideHeight - Px(PA_HEIGHT * H)) < 0.4 Then Exit For
    Next p
    FitLegendHeight ch                      ' no entry left out
    With ch.Legend
        If corner = 5 Then                   ' above the plot, centred on it
            .Left = ch.PlotArea.InsideLeft + (ch.PlotArea.InsideWidth - .Width) / 2
            .Top = ch.PlotArea.InsideTop - .Height - LG_GAP_ABOVE
            ch.Refresh
            Exit Sub
        End If
        If corner = 4 Then                   ' outside, right of the plot
            .Left = ch.PlotArea.InsideLeft + ch.PlotArea.InsideWidth + 18
            .Top = ch.PlotArea.InsideTop
            ch.Refresh
            Exit Sub
        End If
        If corner Mod 2 = 0 Then
            .Left = ch.PlotArea.InsideLeft + ch.PlotArea.InsideWidth - insX - .Width
        Else
            .Left = ch.PlotArea.InsideLeft + insX
        End If
        If corner < 2 Then
            .Top = ch.PlotArea.InsideTop + insY
        Else
            .Top = ch.PlotArea.InsideTop + ch.PlotArea.InsideHeight - insY - .Height
        End If
    End With
    ch.Refresh
End Sub

' Link an axis title to the cell it was read from, so editing the cell
' updates the chart (same as typing =Sheet!$A$1 in the title). If Excel
' can't link it (older versions), the title keeps its plain text.
Private Sub LinkTitle(t As AxisTitle, c As Range)
    On Error Resume Next
    t.Formula = "='" & Replace(c.Worksheet.Name, "'", "''") & "'!" & c.Address(True, True)
End Sub
