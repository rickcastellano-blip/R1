Option Explicit

' ===== style, taken from resize.m (550x400 px figure) =====
Private Const FONT_NAME     As String = "Arial"
Private Const MAT_FIG_W_PT  As Double = 412.5    ' 550 px @ 96 dpi
Private Const MAT_ASPECT    As Double = 1.375    ' 550/400
Private Const MAT_FS_TICKS  As Double = 13.5     ' resize.m: axes FontSize
Private Const MAT_FS_LABEL  As Double = 16       ' resize.m: x/ylabel FontSize
Private Const MAT_LINEW     As Double = 0.5      ' MATLAB default line width
Private Const CH_WIDTH_IN   As Double = 5        ' default figure width (in) when the Width cell is blank
Private Const WIDTH_CELL    As String = "B6"     ' figure width in inches (1-20)
Private Const PA_LEFT       As Double = 0.1505   ' resize.m axes Position
Private Const PA_TOP        As Double = 0.071
Private Const PA_WIDTH      As Double = 0.8
Private Const PA_HEIGHT     As Double = 0.75
Private Const LG_RIGHT      As Double = 0.938    ' 'northeast'
Private Const LG_TOP        As Double = 0.086
Private Const LG_LINESP     As Double = 1.45
Private Const LG_GAP_ABOVE  As Double = 6        ' gap between a legend above the plot and the plot (pt)
Private Const LG_MAX_GROW   As Double = 2        ' the Y axis may grow to this many times its height to fit the legend inside
Private Const TICK_OFFSET   As Long = 20
Private Const GAP_GROUPED   As Long = 150
' colour scheme cell on the Buttons sheet of this workbook: standard / darkening pairs
Private Const SETTINGS_SHEET As String = "Buttons"
Private Const FIG_DIR       As String = _
    "C:\Users\rcastellano\OneDrive - Chasm Advanced Materials\Performance Additives Team\General\Fig Pix"   ' PNG of every chart
Private Const SCHEME_CELL    As String = "A6"
Private Const LABELDIR_CELL  As String = "C6"   ' bar labels: horiz or vert
Private Const LABELFS_CELL   As String = "D6"   ' bar-label font size (pt); blank = LABEL_FS
Private Const LEGOFF_CELL    As String = "E6"   ' "off" = no legend
Private Const LOGOPOS_CELL   As String = "G6"   ' logo: auto, upper left/right, lower left/right, above
Private Const LOGO_DIR      As String = _
    "C:\Users\rcastellano\OneDrive - Chasm Advanced Materials\Performance Additives Team\Logos\External"
Private Const LOGO_W        As Double = 90       ' default logo width (pt, 1.25 in); height keeps the picture's shape
Private Const LOGOW_CELL    As String = "H6"   ' logo width in inches; blank = LOGO_W
Private Const LEGOVER_CELL   As String = "F6"   ' legend that fits no corner: above / right (default); "force above" / "force right" skip the corners
Private Const GAP_SINGLE    As Long = 80
Private Const LABEL_FS      As Double = 10       ' default bar-label font size (pt, not scaled)
' =========================================================

Private ovr As Object                 ' this graph's own settings (ReadOverrides), or Nothing

Sub GenerateStrengthBarGraph()
    Dim src As Range, tws As Worksheet, scope As Range, ur As Range
    Dim cel As Range, tags As Collection, i As Long, nextTop As Double, prevLeft As Double
    Dim wi As Long

    '--- pick the range (you can switch workbooks in this dialog) ----------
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

    ' every graph / bargraph tag, in reading order (rows, then columns); either
    ' graph button takes both kinds: a graph tag is drawn by the LineGraph
    ' module's BuildLineGraph, a bargraph tag here
    Set tags = New Collection
    For Each cel In scope.Cells
        If LCase$(CellText(cel.Value)) = "bargraph" Or IsLineTag(cel.Value) Then tags.Add cel
    Next cel
    If tags.Count = 0 Then
        MsgBox "Could not find a 'graph' or 'bargraph' tag inside the selection.", vbExclamation
        Exit Sub
    End If

    ' charts are stacked down the right of the selection, each no higher
    ' than its tag and never overlapping the one before
    For i = 1 To tags.Count
        If IsLineTag(tags(i).Value) Then
            LineGraph.BuildLineGraph src, tws, scope, ur, tags(i), i, nextTop, prevLeft
        Else
            BuildBarGraph src, tws, scope, ur, tags(i), i, nextTop, prevLeft
        End If
    Next i
    src.Select
End Sub

' A Line Graph tag: graph, graph linlog, graph loglin or graph loglog.
Private Function IsLineTag(v As Variant) As Boolean
    Dim t As String
    If VarType(v) <> vbString Then Exit Function
    t = LCase$(Trim$(v))
    IsLineTag = (t = "graph" Or t = "graph linlog" Or t = "graph loglin" Or t = "graph loglog")
End Function

' One chart for the bargraph tag in f. Its xlabels tag is the first one below
' f in the same column (else anywhere in the selection below f) and before the
' next bargraph tag in that column; without one, the data ends at that next
' tag or the end of the selection.
Public Sub BuildBarGraph(src As Range, tws As Worksheet, scope As Range, ur As Range, _
                          ByVal f As Range, ByVal gIdx As Long, ByRef nextTop As Double, _
                          ByRef prevLeft As Double)
    Dim chL As Double, chT As Double
    Dim tagR As Long, tagC As Long, xlR As Long, xlC As Long, stopR As Long, cel As Range
    Dim labC As Long, valC As Long, errC As Long, nameC As Long
    Dim r As Long, i As Long, j As Long, lastR As Long, p As Long
    Dim blkRow() As Long, blkLab() As String, rc() As Long, lblC() As Long
    Dim nBlk As Long, nRow As Long, nLab As Long
    Dim inBlk As Boolean
    Dim b As Variant, c As Variant, dv As Double, de As Double
    Dim yTitle As String, maxVal As Double, gotNum As Boolean
    Dim co As ChartObject, ch As Chart, clr() As Long
    Dim vRng As Range, eRng As Range, catRng As Range
    Dim W As Double, H As Double, sc As Double
    Dim fsT As Double, fsA As Double, fsL As Double
    Dim wAX As Double, axMax As Double, axStep As Double
    Dim maxLen As Long, rot As Long, paH As Double
    Dim legCorner As Long, legExtraW As Double, legExtraH As Double, vertLbl As Boolean, lblFs As Double
    Dim logoName As String, logoShp As Shape, logoW As Double, logoH As Double
    Dim logoCorner As Long, topBand As Double
    Dim useHdr As Boolean, hE As Long, hX As Long, hN As Long, topShift As Double

    '--- 2. orient on the tags ---------------------------------------------
    tagR = f.Row: tagC = f.Column
    stopR = scope.Row + scope.Rows.Count            ' next bargraph tag in this column
    For Each cel In Application.Intersect(scope, tws.Columns(tagC)).Cells
        If cel.Row > tagR And cel.Row < stopR Then
            If LCase$(CellText(cel.Value)) = "bargraph" Then stopR = cel.Row
        End If
    Next cel
    logoName = FindLogoName(tws, tagR, tagC, stopR)   ' its logo tag
    For Each cel In scope.Cells                     ' its xlabels tag
        If cel.Row > tagR And cel.Row < stopR Then
            If LCase$(CellText(cel.Value)) = "xlabels" Then
                If cel.Column = tagC Then           ' same column wins, then the nearest
                    If xlC <> tagC Or cel.Row < xlR Then xlR = cel.Row: xlC = cel.Column
                ElseIf xlC <> tagC Then
                    If xlR = 0 Or cel.Row < xlR Then xlR = cel.Row: xlC = cel.Column
                End If
            End If
        End If
    Next cel

    valC = tagC: errC = tagC + 1: labC = tagC - 1
    If labC < 1 Then MsgBox "The 'bargraph' tag in " & f.Address(False, False) & _
                            " needs a label column to its left.", vbExclamation: Exit Sub
    If xlC > 1 Then nameC = xlC - 1 Else nameC = labC

    b = tws.Cells(tagR + 1, valC).Value
    If Not IsNum(b) Then yTitle = CellText(b)
    If Len(yTitle) = 0 Then yTitle = "Value"

    If xlR > 0 Then
        lastR = xlR - 1
    Else
        lastR = Application.Min(stopR - 1, ur.Row + ur.Rows.Count - 1)
    End If
    ' the graph's rows end at two fully empty rows (label column to last header column)
    lastR = Application.Min(lastR, GraphEndRow(tws, tagR, tagC, stopR))
    Set ovr = ReadOverrides(tws, tagR, tagC, GraphEndRow(tws, tagR, tagC, stopR))   ' its own settings
    If lastR < tagR + 2 Then MsgBox "No data rows found below the tag in " & _
                                    f.Address(False, False) & ".", vbExclamation: Exit Sub

    ' "errorbar" / "note" headers right of the values pick those columns
    ' ("errorbarx" means nothing for bars). With no errorbar column, errC
    ' points at the sheet's last column, which is always empty.
    useHdr = HeaderCols(tws, tagR + 1, valC + 1, lastR, hE, hX, hN)
    If useHdr Then
        If hE > 0 Then errC = hE Else errC = tws.Columns.Count
    End If

    '--- 3. blocks = SERIES (xgrapher: bars(:,plotnum) = one block) ---------
    ReDim blkRow(1 To lastR - tagR + 2)
    ReDim blkLab(1 To lastR - tagR + 2)
    ReDim rc(1 To lastR - tagR + 2)
    inBlk = False
    ' A block runs over consecutive numeric or error (#N/A) values; an error
    ' is a group with no bar, so the rows still line up with the x labels.
    ' A blank (or text) cell ends the block.
    For r = tagR + 2 To lastR
        b = tws.Cells(r, valC).Value
        c = tws.Cells(r, errC).Value
        If IsNum(b) Or IsError(b) Then
            If Not inBlk Then
                nBlk = nBlk + 1
                blkRow(nBlk) = r
                blkLab(nBlk) = CellText(tws.Cells(r, labC).Value)
                rc(nBlk) = 0
                inBlk = True
            End If
            rc(nBlk) = rc(nBlk) + 1
            If IsNum(b) Then
                gotNum = True
                dv = CDbl(b): de = 0
                If IsNum(c) Then de = CDbl(c)
                If dv + de > maxVal Then maxVal = dv + de
            End If
        Else
            inBlk = False
        End If
    Next r
    If Not gotNum Then nBlk = 0
    If nBlk = 0 Then MsgBox "No numeric data found below the tag in " & _
                            f.Address(False, False) & ".", vbExclamation: Exit Sub
    For j = 1 To nBlk
        If rc(j) > nRow Then nRow = rc(j)
    Next j

    '--- 4. xlabels = CATEGORIES (x axis ticks) ----------------------------
    Set catRng = Nothing
    If xlR > 0 Then
        nLab = 0
        Do While Len(CellText(tws.Cells(xlR + nLab, nameC).Value)) > 0 And nLab < nRow
            nLab = nLab + 1
        Loop
        If nLab > 0 Then Set catRng = tws.Cells(xlR, nameC).Resize(nLab, 1)
        maxLen = 0
        For i = 0 To nLab - 1
            If Len(CellText(tws.Cells(xlR + i, nameC).Value)) > maxLen Then _
                maxLen = Len(CellText(tws.Cells(xlR + i, nameC).Value))
        Next i
    End If

    rot = 0: paH = PA_HEIGHT

    '--- 5. size + scaled type / line weights ------------------------------
    ' Only the width follows the Width cell: the height, type, line weights and
    ' the plot's left and right margins stay those of the default width, so a
    ' wider figure just has a wider plot (whole pixels, so every chart of a
    ' width is the same size)
    W = Px(ReadWidthIn() * 72): H = Px(BaseW() / MAT_ASPECT)
    sc = BaseW() / MAT_FIG_W_PT
    fsT = Application.Max(1, Round(MAT_FS_TICKS * sc, 1))
    fsA = Application.Max(1, Round(MAT_FS_LABEL * sc, 1))
    fsL = fsT
    wAX = Application.Max(0.25, Round(MAT_LINEW * sc, 2))

    '--- 6. new chart (nothing existing is deleted) ------------------------
    ' placed beside its own data: right of the graph's last column, level with
    ' its tag; a chart in the same place as the one made before it in this run
    ' goes below that one instead of on top of it
    chL = tws.Cells(tagR, GraphRightCol(tws, tagR, tagC, lastR) + 1).Left + 12
    chT = tws.Cells(tagR, 1).Top
    If gIdx > 1 And Abs(chL - prevLeft) < W And chT < nextTop Then chT = nextTop
    Set co = tws.ChartObjects.Add(Left:=chL, Top:=chT, Width:=W, Height:=H)
    prevLeft = chL
    co.Name = "BarGraph_" & Format$(Now, "yyyymmdd_hhmmss") & "_" & gIdx
    co.Placement = xlFreeFloating
    Set ch = co.Chart
    ch.ChartType = xlColumnClustered
    Do While ch.SeriesCollection.Count > 0
        ch.SeriesCollection(1).Delete
    Loop

    ' Bar labels: text in the +/- column itself (then no error bars), or
    ' anything (text, or a number such as a % shown as is) in the column after
    ' a numeric +/- column. An empty column ends the search, so a table further
    ' right is never taken as labels.
    ReDim lblC(1 To nBlk)
    For j = 1 To nBlk
        If useHdr Then
            If hN > 0 Then
                If Not ColIsBlank(tws, blkRow(j), rc(j), hN) Then lblC(j) = hN
            End If
        ElseIf ColHasText(tws, blkRow(j), rc(j), errC) Then
            lblC(j) = errC
        ElseIf ColIsBlank(tws, blkRow(j), rc(j), errC) Then
            lblC(j) = 0
        ElseIf Not ColIsBlank(tws, blkRow(j), rc(j), errC + 1) Then
            lblC(j) = errC + 1
        End If
    Next j

    clr = BarColors(ReadScheme(), nBlk)
    vertLbl = ReadVertLabels()
    lblFs = ReadLabelSize()

    '--- 7. one series per block, wired to the source cells ----------------
    For j = 1 To nBlk
        Set vRng = tws.Cells(blkRow(j), valC).Resize(rc(j), 1)
        Set eRng = tws.Cells(blkRow(j), errC).Resize(rc(j), 1)
        With ch.SeriesCollection.NewSeries
            If Len(blkLab(j)) > 0 Then
                .Name = "='" & tws.Name & "'!" & tws.Cells(blkRow(j), labC).Address(True, True)
            Else
                .Name = "Series " & j
            End If
            .Values = vRng
            If Not catRng Is Nothing Then .XValues = catRng
            .Format.Fill.Visible = msoTrue
            .Format.Fill.ForeColor.RGB = clr(j)
            .Format.Line.Visible = msoTrue
            .Format.Line.ForeColor.RGB = RGB(0, 0, 0)
            .Format.Line.Weight = wAX
            If lblC(j) <> errC And errC < tws.Columns.Count Then
                .ErrorBar Direction:=xlY, Include:=xlBoth, _
                          Type:=xlErrorBarTypeCustom, Amount:=eRng, MinusValues:=eRng
                With .ErrorBars
                    .EndStyle = xlCap
                    .Format.Line.ForeColor.RGB = RGB(0, 0, 0)
                    .Format.Line.Weight = wAX
                End With
            End If
        End With
    Next j

    With ch.ChartGroups(1)
        If nBlk = 1 Then .GapWidth = GAP_SINGLE Else .GapWidth = GAP_GROUPED
        .Overlap = 0
    End With

    '--- 8. chart area / fonts --------------------------------------------
    With ch.ChartArea                            ' figure background: no fill
        .Format.Fill.Visible = msoFalse
        .Format.Line.Visible = msoFalse
    End With
    With ch.ChartArea.Font
        .Name = FONT_NAME: .Size = fsT: .Color = RGB(0, 0, 0): .Bold = False
    End With

    '--- 8b. bar labels (after the ChartArea font, which would resize them) --
    For j = 1 To nBlk
        If lblC(j) > 0 Then
            AddBarLabels ch.SeriesCollection(j), tws.Cells(blkRow(j), lblC(j)).Resize(rc(j), 1), vertLbl, lblFs
        End If
    Next j

    '--- 9. axes ----------------------------------------------------------
    NiceScale maxVal, axMax, axStep
    With ch.Axes(xlValue)
        .MinimumScale = 0
        .MaximumScale = axMax
        .MajorUnit = axStep
        .HasMajorGridlines = False
        .HasMinorGridlines = False
        .MajorTickMark = xlTickMarkInside
        .MinorTickMark = xlTickMarkNone
        .TickLabelPosition = xlTickLabelPositionNextToAxis
        .TickLabels.NumberFormat = "0"
        .TickLabels.Font.Name = FONT_NAME
        .TickLabels.Font.Size = fsT
        .Format.Line.Visible = msoTrue
        .Format.Line.ForeColor.RGB = RGB(0, 0, 0)
        .Format.Line.Weight = wAX
        .HasTitle = True
        With .AxisTitle
            .Orientation = xlUpward
            .Text = yTitle
            ' linked only when the cell has a title (otherwise it stays "Value")
            If Len(CellText(tws.Cells(tagR + 1, valC).Value)) > 0 Then LinkTitle ch.Axes(xlValue).AxisTitle, tws.Cells(tagR + 1, valC)
            .Font.Name = FONT_NAME
            .Font.Size = fsA
            .Font.Bold = False
            .Font.Color = RGB(0, 0, 0)
        End With
    End With
    On Error Resume Next
    ch.Axes(xlValue).TickLabels.Offset = TICK_OFFSET
    On Error GoTo 0

    With ch.Axes(xlCategory)
        .HasTitle = False
        .MajorTickMark = xlTickMarkNone
        .MinorTickMark = xlTickMarkNone
        .TickLabelPosition = xlTickLabelPositionLow
        .TickLabels.Font.Name = FONT_NAME
        .TickLabels.Font.Size = fsT
        .Format.Line.Visible = msoTrue
        .Format.Line.ForeColor.RGB = RGB(0, 0, 0)
        .Format.Line.Weight = wAX
    End With
    On Error Resume Next
    ch.Axes(xlCategory).TickLabels.Orientation = rot
    ch.Axes(xlCategory).TickLabels.Offset = TICK_OFFSET
    ch.Axes(xlValue).TickLabels.NumberFormatLinked = True   ' follows the data cells' format
    On Error GoTo 0

    '--- 10. legend -------------------------------------------------------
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

    '--- 11. plot box -----------------------------------------------------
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
            .InsideHeight = Px(paH * H)
        End With
    Next p
    ch.Legend.Left = W - (1 - LG_RIGHT) * BaseW() - ch.Legend.Width
    ch.Legend.Top = LG_TOP * H
    On Error GoTo 0

    ' the logo named left of a "logo" tag, from LOGO_DIR
    If Len(logoName) > 0 Then
        Set logoShp = AddLogo(ch, logoName)
        If Not logoShp Is Nothing Then logoW = logoShp.Width: logoH = logoShp.Height
    End If

    ' pick the logo's corner, then the legend's corner / column count that
    ' covers no bar, raising the axis maximum if no corner is clear, or put
    ' the legend outside the plot
    PlaceBarLegend ch, tws, W, H, nBlk, nRow, ch.ChartGroups(1).GapWidth, fsL * LG_LINESP, _
                   blkRow, rc, valC, errC, lblC, vertLbl, lblFs, ReadLegendAbove(), _
                   ReadLegendForced(), GroupCols(ReadScheme(), nBlk), logoW, logoH, ReadLogoPos(), logoCorner, topBand, _
                   legCorner, legExtraW, legExtraH
    If legCorner = -1 Then ch.HasLegend = False         ' Buttons!E6 = off
    topShift = Px(topBand)                             ' logo / legend above: plot moves down

    On Error Resume Next
    For p = 1 To 2
        With ch.PlotArea
            .InsideLeft = Px(PA_LEFT * BaseW())
            .InsideTop = Px(PA_TOP * H) + topShift
            .InsideWidth = Px(W - (1 - PA_WIDTH) * BaseW())
            .InsideHeight = Px(paH * H)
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
    If Not logoShp Is Nothing Then AnchorLogo ch, logoShp, logoCorner, legCorner, H, logoW, logoH
    LiftBarLabels ch, tws, nBlk, blkRow, rc, valC, errC, lblC   ' just above the error bars
    ch.Refresh                               ' draw the final layout now
    nextTop = co.Top + co.Height + 12
    SaveFigure co                            ' PNG copy in FIG_DIR
End Sub

' A label sits on the bar's top by default, where the error bar's cap runs
' through it: move each one up to sit just above its error bar instead.
Private Sub LiftBarLabels(ch As Chart, tws As Worksheet, ByVal n As Long, blkRow() As Long, _
                          rc() As Long, ByVal valC As Long, ByVal errC As Long, lblC() As Long)
    Dim j As Long, i As Long, v As Variant, e As Variant, pass As Long
    Dim yLo As Double, yHi As Double, pT As Double, pH As Double, yTop As Double, hL As Double
    On Error Resume Next
    ' pass 1 puts every label back on its bar top; Excel only lays them out
    ' again on a redraw, so pass 2 reads them after one and places each with
    ' its bottom just above the top of its error bar
    For pass = 1 To 2
        ch.Refresh
        DoEvents
        yLo = ch.Axes(xlValue).MinimumScale: yHi = ch.Axes(xlValue).MaximumScale
        pT = ch.PlotArea.InsideTop: pH = ch.PlotArea.InsideHeight
        If yHi <= yLo Or pH <= 0 Then Exit Sub
        For j = 1 To n
            If lblC(j) > 0 And lblC(j) <> errC Then
                For i = 1 To rc(j)
                    v = tws.Cells(blkRow(j) + i - 1, valC).Value
                    e = tws.Cells(blkRow(j) + i - 1, errC).Value
                    If Len(CellText(tws.Cells(blkRow(j) + i - 1, lblC(j)).Value)) = 0 Then e = Empty
                    If IsNum(v) And IsNum(e) Then          ' (an empty label is never moved)
                        If ch.SeriesCollection(j).Points(i).HasDataLabel Then
                            With ch.SeriesCollection(j).Points(i).DataLabel
                                If pass = 1 Then
                                    .Position = xlLabelPositionOutsideEnd
                                Else
                                    yTop = pT + (1 - (CDbl(v) + Abs(CDbl(e)) - yLo) / (yHi - yLo)) * pH
                                    ' an upright label is as tall as its text is long, whichever
                                    ' way round Excel reports its size
                                    hL = .Height
                                    If .Orientation = xlUpward And .Width > hL Then hL = .Width
                                    If OkPos(hL) And OkPos(yTop) And hL > 0 Then .Top = yTop - hL - 2
                                End If
                            End With
                        End If
                    End If
                Next i
            End If
        Next j
    Next pass
End Sub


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

' True if every cell in column c, rows r0..r0+n-1, is empty.
Private Function ColIsBlank(ws As Worksheet, r0 As Long, n As Long, c As Long) As Boolean
    ColIsBlank = (Application.CountA(ws.Cells(r0, c).Resize(n, 1)) = 0)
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

' Data labels above each bar, text taken from lblRng (as the Line Graph's
' point labels: linked to the cells on Excel 2013+, static text before that).
Private Sub AddBarLabels(ser As Series, lblRng As Range, ByVal vertLbl As Boolean, _
                         ByVal lblFs As Double)
    Dim i As Long, v As Variant, linked As Boolean

    ser.HasDataLabels = True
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
        .Position = xlLabelPositionOutsideEnd
        If vertLbl Then .Orientation = xlUpward Else .Orientation = xlHorizontal
        .Font.Name = FONT_NAME
        .Font.Size = lblFs
        .Font.Bold = False
        .Font.Color = RGB(0, 0, 0)
    End With

    ' error cells get no label. A blank cell keeps its (empty) label when the
    ' labels are linked to the cells, so a note typed in later shows up by
    ' itself; such a label is never moved by the macro (moving an empty label
    ' is what once saved an impossible position and damaged a workbook)
    For i = 1 To Application.Min(lblRng.Rows.Count, ser.Points.Count)
        v = lblRng.Cells(i, 1).Value
        If IsError(v) Then
            ser.Points(i).HasDataLabel = False
        ElseIf Len(Trim$(CStr(v))) = 0 Then
            If Not linked Then ser.Points(i).HasDataLabel = False
        ElseIf Not linked Then
            ser.Points(i).DataLabel.Text = lblRng.Cells(i, 1).Text   ' as displayed
        End If
    Next i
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

' True for an ordinary number: False for the "not a number" Excel can report
' for a label it has no position for (writing that back damages the file).
Private Function OkPos(ByVal v As Double) As Boolean
    OkPos = (v > -1E+30 And v < 1E+30)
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
' overflow, logo position, logo width), with its value in the cell to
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
                 "logo position", "logo width"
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

' Link an axis title to the cell it was read from, so editing the cell
' updates the chart (same as typing =Sheet!$A$1 in the title). If Excel
' can't link it (older versions), the title keeps its plain text.
Private Sub LinkTitle(t As AxisTitle, c As Range)
    On Error Resume Next
    t.Formula = "='" & Replace(c.Worksheet.Name, "'", "''") & "'!" & c.Address(True, True)
End Sub

'--- legend placement (same approach as the line graph's) -------------------
' Tries every corner (top-right, top-left, bottom-right, bottom-left) with 1
' or 2 legend columns and keeps the one that covers no bar (error bars
' included), preferring top-right and one column. If none is clear it raises
' the Y maximum one major step at a time (up to LG_MAX_GROW x its height) and takes the first level
' where any layout is clear. If no level clears a corner, or the legend is too
' big for the plot, the axis is put back and the legend goes outside the plot
' on the right, with the chart widened to fit it.
Private Sub PlaceBarLegend(ch As Chart, tws As Worksheet, ByVal W As Double, ByVal H As Double, _
                           ByVal n As Long, ByVal nCat As Long, ByVal gapPct As Double, _
                           ByVal lineH As Double, blkRow() As Long, rc() As Long, _
                           ByVal valC As Long, ByVal errC As Long, lblC() As Long, _
                           ByVal vertLbl As Boolean, ByVal lblFs As Double, ByVal legAbove As Boolean, _
                           ByVal legForced As Boolean, ByVal gCols As Long, ByVal logoW As Double, ByVal logoH As Double, _
                           ByVal logoPos As String, ByRef logoCorner As Long, ByRef topBand As Double, _
                           ByRef legCorner As Long, ByRef extraW As Double, ByRef extraH As Double)
    Dim bx0() As Double, bx1() As Double, by0() As Double, by1() As Double, nB As Long
    Dim bL() As Double, t As Variant
    Dim j As Long, cIdx As Long, v As Variant, e As Variant, barW As Double, barTop As Double
    Dim pL As Double, pT As Double, pW As Double, pH As Double, insX As Double, insY As Double
    Dim w1 As Double, h1 As Double, eW As Double, eH As Double, padW As Double, padH As Double
    Dim i As Long, eWh As Double, gapH As Double, kMax As Long, yHi0 As Double
    Dim yLo As Double, yHi As Double, iter As Long, k As Long, corner As Long, rws As Long
    Dim hits As Long, sc As Long, lw As Double, lh As Double, lx As Double, ly As Double
    Dim bSc As Long, bHits As Long, bK As Long, bC As Long
    Dim bW As Double, bH As Double, bX As Double, bY As Double

    Dim lgRank As Variant, cNames As Variant, yStart As Double, lgX As Double, lgY As Double, kMin As Long, ew3 As Double
    On Error GoTo Done
    legCorner = 0: extraW = 0: extraH = 0: logoCorner = -1: topBand = 0
    If n < 1 Or nCat < 1 Then Exit Sub

    ' bars as rectangles: x in category units (category c spans c-0.5..c+0.5),
    ' y from 0 to value + error
    ReDim bx0(1 To n * nCat): ReDim bx1(1 To n * nCat)
    ReDim by0(1 To n * nCat): ReDim by1(1 To n * nCat)
    ReDim bL(1 To n * nCat)
    barW = 1# / (n + gapPct / 100#)
    For j = 1 To n
        For cIdx = 1 To rc(j)
            v = tws.Cells(blkRow(j) + cIdx - 1, valC).Value
            If IsNum(v) Then
                e = tws.Cells(blkRow(j) + cIdx - 1, errC).Value
                barTop = CDbl(v)
                If IsNum(e) And lblC(j) <> errC Then barTop = barTop + Abs(CDbl(e))
                nB = nB + 1
                If lblC(j) > 0 Then                  ' a label sits above the bar
                    t = tws.Cells(blkRow(j) + cIdx - 1, lblC(j)).Value
                    If Len(CellText(t)) > 0 Then
                        If vertLbl Then            ' rotated: as tall as the text is long
                            bL(nB) = Len(tws.Cells(blkRow(j) + cIdx - 1, lblC(j)).Text) * lblFs * 0.6 + 4
                        Else
                            bL(nB) = lblFs * 1.3 + 2
                        End If
                    End If
                End If
                bx0(nB) = cIdx - 0.5 + (gapPct / 100#) * barW / 2# + (j - 1) * barW
                bx1(nB) = bx0(nB) + barW
                If barTop >= 0 Then by0(nB) = 0: by1(nB) = barTop Else by0(nB) = barTop: by1(nB) = 0
            End If
        Next cIdx
    Next j

    pL = Px(PA_LEFT * BaseW()): pT = Px(PA_TOP * H): pW = Px(W - (1 - PA_WIDTH) * BaseW()): pH = Px(PA_HEIGHT * H)
    insX = (PA_LEFT + PA_WIDTH - LG_RIGHT) * BaseW()
    insY = (LG_TOP - PA_TOP) * H

    ' measure the legend as Excel lays it out (one column, every entry shown)
    With ch.Legend
        .Position = xlLegendPositionRight
        .IncludeInLayout = False
    End With
    ch.Refresh
    DoEvents
    w1 = ch.Legend.Width: h1 = ch.Legend.Height
    If h1 < n * lineH Then h1 = n * lineH + 4
    On Error Resume Next
    For i = 1 To ch.Legend.LegendEntries.Count
        If ch.Legend.LegendEntries(i).Width > eW Then eW = ch.Legend.LegendEntries(i).Width
        If ch.Legend.LegendEntries(i).Height > eH Then eH = ch.Legend.LegendEntries(i).Height
    Next i
    On Error GoTo Done
    If eW <= 0 Or eW > w1 Or eH <= 0 Or n * eH > h1 Then eW = w1: eH = h1 / n
    padW = w1 - eW
    padH = h1 - n * eH
    ' Excel can report entries spread over a tall box; one line of text is
    ' all an entry needs, so the rows are never taller than that
    If eH > lineH Then eH = lineH
    If padH > 8 Then padH = 8
    If padH < 4 Then padH = 4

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

    ' horizontal layout (used for 2 columns) spaces entries differently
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
        ew3 = eWh + 2                            ' as Excel measured it (3-column legends)
        ' Excel's own measure of the widest entry is exact unless it cut a long
        ' name short (then it falls well under the estimate): use it, so a
        ' 2-column legend isn't sized wider than it draws
        If eWh >= 0.6 * estE Then eWh = eWh + 2 Else eWh = estE
        If gapH < 4 Or gapH > 40 Then gapH = 12
    End If
    kMax = n: If kMax > 2 Then kMax = 2
    ' darkening triplets: always 3 columns, so each row holds one shade and
    ' each column one colour (inside corners and above alike)
    kMin = 1: If gCols > 0 Then kMin = gCols: kMax = gCols

    ' room for the labels first: while a label (estimated size, above its
    ' error bar) would poke out of the top of the plot, raise the Y maximum a
    ' step (up to 6). This becomes the axis the legend is fitted to.
    For iter = 1 To 6
        yLo = ch.Axes(xlValue).MinimumScale: yHi = ch.Axes(xlValue).MaximumScale
        If yHi <= yLo Then Exit For
        hits = 0
        For i = 1 To nB
            If bL(i) > 0 Then
                If pT + (1 - (by1(i) - yLo) / (yHi - yLo)) * pH - bL(i) < pT Then hits = hits + 1
            End If
        Next i
        If hits = 0 Then Exit For
        With ch.Axes(xlValue)
            .MaximumScale = yHi + .MajorUnit
        End With
    Next iter

    ' the logo next: "above" puts it over the plot (the chart grows taller);
    ' a named corner is used as given, "auto" takes the clearest corner
    ' (upper left first). Either way the Y maximum is raised a step at a time
    ' (within LG_MAX_GROW) until no bar or label runs under it.
    If logoW > 0 Then
        If logoPos = "above" Then
            logoCorner = 5
            topBand = LG_GAP_ABOVE + logoH + LG_GAP_ABOVE
        Else
            cNames = Array("upper right", "upper left", "lower right", "lower left")
            lgRank = Array(1, 0, 3, 2)
            yStart = ch.Axes(xlValue).MaximumScale
            For iter = 0 To 40
                yLo = ch.Axes(xlValue).MinimumScale: yHi = ch.Axes(xlValue).MaximumScale
                bSc = 2147483647
                For corner = 0 To 3
                    If logoPos = "auto" Or logoPos = cNames(corner) Then
                        If corner Mod 2 = 0 Then lx = pL + pW - insX - logoW Else lx = pL + insX
                        If corner < 2 Then ly = pT + insY Else ly = pT + pH - insY - logoH
                        hits = BarHits(lx, ly, logoW, logoH, nB, bx0, bx1, by0, by1, bL, nCat, _
                                       yLo, yHi, pL, pT, pW, pH)
                        If hits * 1000 + lgRank(corner) < bSc Then
                            bSc = hits * 1000 + lgRank(corner): bHits = hits: logoCorner = corner
                        End If
                    End If
                Next corner
                If bHits = 0 Or Left$(logoPos, 5) = "lower" Then Exit For   ' raising can't clear a lower corner
                With ch.Axes(xlValue)
                    If yHi + .MajorUnit > yLo + LG_MAX_GROW * (yStart - yLo) + .MajorUnit / 1000 Then Exit For
                    .MaximumScale = yHi + .MajorUnit
                End With
            Next iter
            If bHits > 0 Then ch.Axes(xlValue).MaximumScale = yStart    ' no clear spot: don't stretch the axis for it
        End If
    End If
    extraH = topBand
    If logoCorner >= 0 And logoCorner <= 3 Then      ' where the logo sits, for the legend
        If logoCorner Mod 2 = 0 Then lgX = pL + pW - insX - logoW Else lgX = pL + insX
        If logoCorner < 2 Then lgY = pT + insY Else lgY = pT + pH - insY - logoH
    End If

    yHi0 = ch.Axes(xlValue).MaximumScale
    If ReadLegendOff() Then legCorner = -1: Exit Sub    ' no legend: only the label room
    If legForced Then GoTo Outside                      ' K3 "force ...": no corner search

    For iter = 0 To 40
        yLo = ch.Axes(xlValue).MinimumScale: yHi = ch.Axes(xlValue).MaximumScale
        bSc = 2147483647
        For k = kMin To kMax
            rws = -Int(-n / k)
            If k = 1 Then lw = eW + padW Else lw = k * eWh + (k - 1) * gapH + padW + 4
            If gCols > 0 And ew3 > 2 Then lw = k * ew3 + (k - 1) * gapH + padW + 4   ' measured, not estimated
            lh = rws * eH + padH + 1
            If lw <= pW - 2 * insX And lh <= pH - 2 * insY Then
                For corner = 0 To 3                  ' 0 TR, 1 TL, 2 BR, 3 BL
                    If corner Mod 2 = 0 Then lx = pL + pW - insX - lw Else lx = pL + insX
                    If corner < 2 Then ly = pT + insY Else ly = pT + pH - insY - lh
                    hits = BarHits(lx, ly, lw, lh, nB, bx0, bx1, by0, by1, bL, nCat, _
                                   yLo, yHi, pL, pT, pW, pH)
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
        If bHits = 0 Then Exit For
        ' room at the top, a step at a time, while the axis stays within
        ' LG_MAX_GROW times the height it started at
        With ch.Axes(xlValue)
            If yHi + .MajorUnit > yLo + LG_MAX_GROW * (yHi0 - yLo) + .MajorUnit / 1000 Then Exit For
            .MaximumScale = yHi + .MajorUnit
        End With
    Next iter
    If bHits > 0 Then GoTo Outside              ' no corner is clear at any level

    ' a 2-column legend only wraps into rows in horizontal (top) layout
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
    For wq = 1 To IIf(gCols > 0, 2, 4)         ' (a grouped legend only a little: wider could fit one more)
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
    legCorner = bC
    Exit Sub

Outside:
    Dim fs As Double, maxLen As Long, nm As String
    Dim wrapTry As Long, hMinE As Double, hMaxE As Double, hEnt As Double, perRow As Long
    ch.Axes(xlValue).MaximumScale = yHi0

    If legAbove Then
        ' legend above the plot (Buttons!F6 = above): entries in rows as wide
        ' as the plot, the chart made taller by the legend's height and the
        ' plot moved down by the same amount; nothing else changes
        perRow = Int((pW - padW - 4 + gapH) / (eWh + gapH))
        If perRow < 1 Then perRow = 1
        If perRow > n Then perRow = n
        If gCols > 0 And ew3 > 2 Then
            If gCols * ew3 + (gCols - 1) * gapH + padW + 4 <= pW Then perRow = gCols
        End If
        rws = -Int(-n / perRow)
        lw = perRow * eWh + (perRow - 1) * gapH + padW + 4
        If gCols > 0 And perRow = gCols Then lw = gCols * ew3 + (gCols - 1) * gapH + padW + 4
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

    ' legend outside the plot on the right, chart widened (and made taller if
    ' needed) first, sized from the longest series name and widened until no
    ' name wraps
    fs = lineH / LG_LINESP
    For j = 1 To ch.SeriesCollection.Count
        nm = ch.SeriesCollection(j).Name
        If Len(nm) > maxLen Then maxLen = Len(nm)
    Next j
    lw = 30 + maxLen * fs * 0.64          ' Arial with capitals and digits runs ~0.6 em a character
    lh = n * fs * LG_LINESP + 12
    extraW = lw + 24
    extraH = topBand
    If pT + lh + 8 > H Then extraH = topBand + pT + lh + 8 - H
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
        .Left = pL + pW + 18
        .Top = pT
        .Width = lw
        .Height = lh
    End With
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
        If hMinE <= 0 Or hMaxE < hMinE * 1.5 Then Exit For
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

' Number of bars (with their labels) the legend box plus a 2 pt margin would cover.
Private Function BarHits(ByVal lx As Double, ByVal ly As Double, ByVal lw As Double, _
                         ByVal lh As Double, ByVal nB As Long, bx0() As Double, bx1() As Double, _
                         by0() As Double, by1() As Double, bL() As Double, _
                         ByVal nCat As Long, _
                         ByVal yLo As Double, ByVal yHi As Double, ByVal pL As Double, _
                         ByVal pT As Double, ByVal pW As Double, ByVal pH As Double) As Long
    Const PAD As Double = 2
    Dim i As Long, xa As Double, xb As Double, ya As Double, yb As Double
    If yHi <= yLo Then Exit Function
    For i = 1 To nB
        xa = pL + (bx0(i) - 0.5) / nCat * pW
        xb = pL + (bx1(i) - 0.5) / nCat * pW
        ya = pT + (1 - (by1(i) - yLo) / (yHi - yLo)) * pH      ' bar top on screen
        yb = pT + (1 - (by0(i) - yLo) / (yHi - yLo)) * pH      ' bar bottom
        If bL(i) > 0 Then                                       ' label above the bar
            ya = ya - bL(i)                                     ' (labels sit above the error bar)
        End If
        If xb > lx - PAD And xa < lx + lw + PAD And yb > ly - PAD And ya < ly + lh + PAD Then
            BarHits = BarHits + 1
        End If
    Next i
End Function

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

' Align the legend to its corner of the plot box as finally drawn (or beside
' it for corner 4), using the size Excel actually gave it.
' corner: 0 top-right, 1 top-left, 2 bottom-right, 3 bottom-left, 4 outside right.
Private Sub AnchorLegend(ch As Chart, ByVal corner As Long, ByVal W As Double, ByVal H As Double, _
                         Optional ByVal topShift As Double = 0)
    Dim insX As Double, insY As Double, p As Long
    On Error Resume Next
    ch.Refresh
    DoEvents
    insX = (PA_LEFT + PA_WIDTH - LG_RIGHT) * BaseW()
    insY = (LG_TOP - PA_TOP) * H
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
        If corner = 5 Then                       ' above the plot, centred on it
            .Left = ch.PlotArea.InsideLeft + (ch.PlotArea.InsideWidth - .Width) / 2
            .Top = ch.PlotArea.InsideTop - .Height - LG_GAP_ABOVE
            ch.Refresh
            Exit Sub
        End If
        If corner = 4 Then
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

' Buttons!A6: "darkening pairs" (any case); anything else, a blank cell or a
' missing sheet means standard.
' Bar-label direction from Buttons!C6: "vert" turns them upright, anything
' else (horiz, blank) leaves them horizontal.
Private Function ReadVertLabels() As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SETTINGS_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    ReadVertLabels = (LCase$(CellText(SettingValue("labels", LABELDIR_CELL))) = "vert")
End Function

' Bar-label font size from Buttons!D6 (points, 4-72); blank or not a number
' gives LABEL_FS.
Private Function ReadLabelSize() As Double
    Dim ws As Worksheet, v As Variant
    ReadLabelSize = LABEL_FS
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SETTINGS_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    v = SettingValue("label size", LABELFS_CELL)
    If IsNum(v) Then
        If CDbl(v) > 0 Then ReadLabelSize = Application.Min(72, Application.Max(4, CDbl(v)))
    End If
End Function

' Legend from Buttons!E6: "off" draws none (ReadLegendOff); overflow from Buttons!F6: "above" puts a legend that fits no corner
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

' Buttons!F6 "force right" / "force above": the legend goes outside the plot
' straight away, without trying the corners.
Private Function ReadLegendForced() As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SETTINGS_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    ReadLegendForced = (Left$(LCase$(CellText(SettingValue("legend overflow", LEGOVER_CELL))), 6) = "force ")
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

' Logo position from Buttons!G6: auto (also blank / anything else), upper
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

' Logo width from Buttons!H6 in inches (0.25-10); blank or not a number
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
' chart as wide as Buttons!H6 says (LOGO_W if blank), in its own proportions. Nothing if no such file.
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
' the legend), or above the plot at its left edge (corner 5); a legend also
' above is kept to the logo's right.
Private Sub AnchorLogo(ch As Chart, shp As Shape, ByVal corner As Long, ByVal legCorner As Long, _
                       ByVal H As Double, ByVal lgW As Double, ByVal lgH As Double)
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

' Legend columns for the darkening schemes: 3 for triplets, 4 for quads (one
' shade per row, one colour per column), when there are that many series;
' 0 = no fixed column count.
Private Function GroupCols(ByVal scheme As String, ByVal n As Long) As Long
    Select Case scheme
        Case "triplets": If n >= 3 Then GroupCols = 3
        Case "quads":    If n >= 4 Then GroupCols = 4
    End Select
End Function

Private Function ReadScheme() As String
    Dim ws As Worksheet
    ReadScheme = "standard"
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SETTINGS_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    Select Case LCase$(CellText(SettingValue("color scheme", SCHEME_CELL)))
        Case "darkening pairs": ReadScheme = "pairs"
        Case "darkening triplets": ReadScheme = "triplets"
        Case "darkening quads": ReadScheme = "quads"
        Case "pairs": ReadScheme = "lightpairs"
        Case "triplets": ReadScheme = "lighttriplets"
    End Select
End Function

' A colour moved toward white (s > 0: that fraction of the way) or toward
' black (s < 0: darkened by that fraction); Shade(c, 0.5) is the "light" and
' Shade(c, -0.4) the "dark" of the darkening schemes.
Private Function Shade(ByVal clr As Long, ByVal sh As Double) As Long
    Dim r As Double, g As Double, b As Double
    r = clr And &HFF&: g = (clr \ &H100&) And &HFF&: b = (clr \ &H10000) And &HFF&
    If sh >= 0 Then
        Shade = RGB(r + (255 - r) * sh, g + (255 - g) * sh, b + (255 - b) * sh)
    Else
        Shade = RGB(r * (1 + sh), g * (1 + sh), b * (1 + sh))
    End If
End Function

' One fill colour per series (1..n).
'   standard - the xgrapher.m color1 list (as Line Graph), repeating after 13
'   pairs    - light blue, light red, blue, red, dark blue, dark red, repeating;
'              with four pairs (7-8 series) four shades: light and dark as
'              here, two evenly between them
'   triplets - light blue, light red, light gray, blue, red, gray,
'              dark blue, dark red, black, repeating
'   Blue and red are the standard ones; light = halfway to white, dark = 60 %
'   of the colour. Gray is (72,72,72), light gray halfway to white, and the
'   darkest is the standard black. A single pair / triplet (n up to 2 / 3) is
'   just the middle row (blue, red, gray).
'   quads    - darkening triplets plus the standard green: light blue, light
'              red, light gray, light green, blue, red, gray, green, dark blue,
'              dark red, black, dark green, repeating; one quad (n up to 4) is
'              blue, red, gray, green.
'   lightpairs - ("pairs") each standard colour as a light / full pair, in the
'              standard order: light blue, blue, light red, red, gray, black,
'              ..., repeating after 26; light = halfway to white
'   lighttriplets - ("triplets") the same with a dark one after each pair:
'              light blue, blue, dark blue, light red, red, dark red, ...,
'              repeating after 39; dark = 60 % of the colour. Black, which can't
'              darken, is light gray, gray, black as in darkening triplets
Private Function BarColors(scheme As String, n As Long) As Long()
    Dim c() As Long, pal As Variant, hues As Variant, i As Long, k As Long
    Dim hR As Long, hG As Long, hB As Long, lv As Long

    If n < 1 Then n = 1
    ReDim c(1 To n)
    If scheme = "pairs" Or scheme = "triplets" Or scheme = "quads" Then
        hues = Array(RGB(4, 65, 215), RGB(225, 0, 21), RGB(72, 72, 72), RGB(23, 105, 14))
        Select Case scheme
            Case "pairs": k = 2
            Case "triplets": k = 3
            Case Else: k = 4
        End Select
        ReDim pal(0 To 3 * k - 1)
        For i = 0 To k - 1
            hR = hues(i) And &HFF&
            hG = (hues(i) \ &H100&) And &HFF&
            hB = (hues(i) \ &H10000) And &HFF&
            pal(i) = RGB((hR + 255) \ 2, (hG + 255) \ 2, (hB + 255) \ 2)
            pal(k + i) = hues(i)
            pal(2 * k + i) = RGB(hR * 0.6, hG * 0.6, hB * 0.6)
        Next i
        If k >= 3 Then pal(2 * k + 2) = RGB(20, 20, 20)   ' gray darkens to the standard black
        ' four pairs (7-8 series): four shades, the lightest and darkest as above
        ' and two between them: a quarter of the way to white, and 20 % darker
        If k = 2 And n > 6 And n <= 8 Then
            ReDim pal(0 To 7)
            For i = 0 To 1
                For lv = 0 To 3
                    pal(2 * lv + i) = Shade(hues(i), Array(0.5, 0.25, -0.2, -0.4)(lv))
                Next lv
            Next i
        End If
        If n <= k Then                           ' a single group: the plain colours
            For i = 1 To n
                c(i) = hues(i - 1)
            Next i
            BarColors = c
            Exit Function
        End If
    Else
        pal = Array(RGB(4, 65, 215), RGB(225, 0, 21), RGB(20, 20, 20), RGB(23, 105, 14), _
                    RGB(5, 66, 105), RGB(140, 87, 5), RGB(115, 5, 5), RGB(50, 21, 79), _
                    RGB(36, 186, 120), RGB(184, 93, 33), RGB(237, 143, 136), _
                    RGB(224, 219, 110), RGB(157, 162, 248))
        ' standard: the third colour is the darkening triplets' gray (72,72,72)
        ' rather than near-black, so dark bars stay readable
        If scheme = "standard" Then pal(2) = RGB(72, 72, 72)
        If scheme = "lightpairs" Or scheme = "lighttriplets" Then
            If scheme = "lightpairs" Then i = 2 Else i = 3     ' colours per group
            hues = pal
            ReDim pal(0 To i * (UBound(hues) + 1) - 1)
            For k = 0 To UBound(hues)
                hR = hues(k) And &HFF&
                hG = (hues(k) \ &H100&) And &HFF&
                hB = (hues(k) \ &H10000) And &HFF&
                pal(i * k) = RGB((hR + 255) \ 2, (hG + 255) \ 2, (hB + 255) \ 2)
                pal(i * k + 1) = hues(k)
                If i = 3 Then pal(i * k + 2) = RGB(hR * 0.6, hG * 0.6, hB * 0.6)
                If i = 3 And hues(k) = RGB(20, 20, 20) Then
                    ' black can't darken: light gray, gray, black, as in darkening triplets
                    pal(i * k) = RGB(163, 163, 163)
                    pal(i * k + 1) = RGB(72, 72, 72)
                    pal(i * k + 2) = RGB(20, 20, 20)
                End If
            Next k
        End If
    End If
    For i = 1 To n
        c(i) = pal((i - 1) Mod (UBound(pal) + 1))
    Next i
    BarColors = c
End Function
