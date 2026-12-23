Attribute VB_Name = "modGMAdvanced"
Option Explicit

Private Const GM_ARROW_PREFIX As String = "GM_ScatterArrow_"

Public Function GM_ApplyPointLabelFormatting(ByVal ser As Series, ByVal startPoint As Long, _
    ByVal latestColor As Long, ByVal previousColor As Long, ByVal olderColor As Long, _
    ByVal applySize As Boolean, ByVal fontSize As Long, ByVal applyBold As Boolean) As Boolean
    Dim i As Long, n As Long, pt As Point
    On Error GoTo Failed
    n = ser.Points.Count
    If startPoint > n Then GoTo Failed
    For i = startPoint To n
        Set pt = ser.Points(i)
        If pt.HasDataLabel Then
            With pt.DataLabel.Font
                If i = n Then
                    .Color = latestColor
                ElseIf i = n - 1 Then
                    .Color = previousColor
                Else
                    .Color = olderColor
                End If
                If applySize Then .Size = fontSize
                ' チェックありなら太字、なしなら標準に戻す
                .Bold = applyBold
            End With
        End If
    Next i
    GM_ApplyPointLabelFormatting = True
    Exit Function
Failed:
    GM_ApplyPointLabelFormatting = False
End Function

Public Function GM_ApplyPointMarkerSizes(ByVal ser As Series, ByVal startPoint As Long, _
    ByVal latestSize As Long, ByVal previousSize As Long, ByVal olderSize As Long) As Boolean
    Dim i As Long, n As Long, pt As Point
    On Error GoTo Failed
    n = ser.Points.Count
    If startPoint > n Then GoTo Failed
    For i = startPoint To n
        Set pt = ser.Points(i)
        If i = n Then
            pt.MarkerSize = latestSize
        ElseIf i = n - 1 Then
            pt.MarkerSize = previousSize
        Else
            pt.MarkerSize = olderSize
        End If
    Next i
    GM_ApplyPointMarkerSizes = True
    Exit Function
Failed:
    GM_ApplyPointMarkerSizes = False
End Function

Public Function GM_CreateScatterSequenceArrows(ByVal co As ChartObject, ByVal ser1 As Series, _
    ByVal ser2 As Series, ByVal startPoint As Long, ByVal latestColor As Long, _
    ByVal previousColor As Long, ByVal olderColor As Long, ByVal lineWeight As Double, _
    ByVal lineStyle As String, ByVal endArrowStyle As String) As Long

    Dim chartObj As Chart, axX As Axis, axY As Axis, axisGroup As XlAxisGroup
    Dim x1 As Variant, y1 As Variant, x2 As Variant, y2 As Variant
    Dim px() As Double, py() As Double, pointPairNo() As Long
    Dim count As Long, maxCount As Long
    Dim i As Long, xVal As Double, yVal As Double
    Dim xMin As Double, xMax As Double, yMin As Double, yMax As Double
    Dim leftPos As Double, topPos As Double, plotW As Double, plotH As Double
    Dim shp As Shape, seg As Long, colorValue As Long, pairNo As Long
    Dim dashValue As MsoLineDashStyle, arrowValue As MsoArrowheadStyle

    On Error GoTo Failed
    If co Is Nothing Then GoTo Failed
    If startPoint < 1 Then GoTo Failed

    Set chartObj = co.Chart
    axisGroup = ser1.AxisGroup
    If ser2.AxisGroup <> axisGroup Then GoTo Failed

    Set axX = chartObj.Axes(xlCategory, axisGroup)
    Set axY = chartObj.Axes(xlValue, axisGroup)
    If axX.ScaleType = xlLogarithmic Or axY.ScaleType = xlLogarithmic Then GoTo Failed

    xMin = axX.MinimumScale: xMax = axX.MaximumScale
    yMin = axY.MinimumScale: yMax = axY.MaximumScale
    If xMax = xMin Or yMax = yMin Then GoTo Failed

    leftPos = chartObj.PlotArea.InsideLeft
    topPos = chartObj.PlotArea.InsideTop
    plotW = chartObj.PlotArea.InsideWidth
    plotH = chartObj.PlotArea.InsideHeight
    If plotW <= 0 Or plotH <= 0 Then GoTo Failed

    x1 = ser1.XValues: y1 = ser1.Values
    x2 = ser2.XValues: y2 = ser2.Values
    maxCount = ser1.Points.Count
    If ser2.Points.Count > maxCount Then maxCount = ser2.Points.Count
    If startPoint > maxCount Then GoTo Failed

    ReDim px(1 To maxCount * 2)
    ReDim py(1 To maxCount * 2)
    ReDim pointPairNo(1 To maxCount * 2)

    ' 元マクロと同じく、A(i) → B(i) → A(i+1) → B(i+1) の順に有効点を並べる。
    ' 欠損点は飛ばすが、各点が属するペア番号は保持する。
    For i = startPoint To maxCount
        If i <= ser1.Points.Count Then
            If GM_ReadXY(x1, y1, i, xVal, yVal) Then
                count = count + 1
                GM_MapXY xVal, yVal, xMin, xMax, yMin, yMax, leftPos, topPos, plotW, plotH, axX.ReversePlotOrder, axY.ReversePlotOrder, px(count), py(count)
                pointPairNo(count) = i
            End If
        End If

        If i <= ser2.Points.Count Then
            If GM_ReadXY(x2, y2, i, xVal, yVal) Then
                count = count + 1
                GM_MapXY xVal, yVal, xMin, xMax, yMin, yMax, leftPos, topPos, plotW, plotH, axX.ReversePlotOrder, axY.ReversePlotOrder, px(count), py(count)
                pointPairNo(count) = i
            End If
        End If
    Next i

    If count < 2 Then GoTo Failed

    dashValue = GM_GetDashStyle(lineStyle)
    arrowValue = GM_GetArrowStyle(endArrowStyle)

    ' Graph Editorが作成した既存矢印だけを作り直す。
    GM_DeleteScatterSequenceArrows co

    For seg = 1 To count - 1
        ' 元マクロの pairNo 判定を再現。
        ' 最新ペアの2本を最新色、その1つ前のペアの2本を前回色にする。
        pairNo = pointPairNo(seg + 1)
        If pairNo = maxCount Then
            colorValue = latestColor
        ElseIf pairNo = maxCount - 1 Then
            colorValue = previousColor
        Else
            colorValue = olderColor
        End If

        Set shp = chartObj.Shapes.AddLine(CSng(px(seg)), CSng(py(seg)), CSng(px(seg + 1)), CSng(py(seg + 1)))
        shp.Name = GM_ARROW_PREFIX & Format$(seg, "0000")
        shp.AlternativeText = "GraphEditorScatterSequenceArrow"

        ' 矢印先端などの設定後にDashStyleを設定し、選択した線種を確実に反映させる。
        With shp.Line
            .Visible = msoTrue
            .ForeColor.RGB = colorValue
            .Weight = lineWeight
            .BeginArrowheadStyle = msoArrowheadNone
            .EndArrowheadStyle = arrowValue
        End With
        ' 矢印形状の設定後に線種を適用。Office側の再設定で実線に戻るのを避けるため最後に指定する。
        shp.Line.DashStyle = dashValue
    Next seg

    GM_CreateScatterSequenceArrows = count - 1
    Exit Function

Failed:
    GM_CreateScatterSequenceArrows = 0
End Function

Public Function GM_DeleteScatterSequenceArrows(ByVal co As ChartObject) As Long
    Dim i As Long, shp As Shape, isOwned As Boolean
    If co Is Nothing Then Exit Function
    On Error Resume Next
    For i = co.Chart.Shapes.Count To 1 Step -1
        Set shp = Nothing
        Set shp = co.Chart.Shapes(i)
        If Not shp Is Nothing Then
            isOwned = False
            ' 旧版との互換性：名前の接頭辞で識別
            isOwned = (Left$(shp.Name, Len(GM_ARROW_PREFIX)) = GM_ARROW_PREFIX)
            ' 新版：AlternativeText の識別情報でも判定
            If Not isOwned Then isOwned = (shp.AlternativeText = "GraphEditorScatterSequenceArrow")
            If isOwned Then
                shp.Delete
                GM_DeleteScatterSequenceArrows = GM_DeleteScatterSequenceArrows + 1
            End If
        End If
    Next i
    On Error GoTo 0
End Function

Private Function GM_ReadXY(ByVal xValues As Variant, ByVal yValues As Variant, ByVal pointIndex As Long, _
    ByRef xOut As Double, ByRef yOut As Double) As Boolean
    Dim vx As Variant, vy As Variant
    On Error GoTo Failed
    vx = GM_ArrayItem(xValues, pointIndex)
    vy = GM_ArrayItem(yValues, pointIndex)
    If IsError(vx) Or IsError(vy) Then GoTo Failed
    If Not IsNumeric(vx) Or Not IsNumeric(vy) Then GoTo Failed
    xOut = CDbl(vx): yOut = CDbl(vy)
    GM_ReadXY = True
    Exit Function
Failed:
    GM_ReadXY = False
End Function

Private Function GM_ArrayItem(ByVal values As Variant, ByVal pointIndex As Long) As Variant
    Dim firstDim As Long, secondDim As Long
    On Error GoTo Failed

    If IsObject(values) Then
        ' Series.XValues / Values がRangeオブジェクトとして返る場合にも対応。
        GM_ArrayItem = values.Cells(pointIndex).Value
    ElseIf IsArray(values) Then
        firstDim = LBound(values, 1)
        On Error Resume Next
        Err.Clear
        secondDim = LBound(values, 2)
        If Err.Number = 0 Then
            On Error GoTo Failed
            ' 2次元配列は、横方向の1行配列・縦方向の1列配列の両方に対応。
            If UBound(values, 1) - firstDim + 1 >= pointIndex Then
                GM_ArrayItem = values(firstDim + pointIndex - 1, secondDim)
            Else
                GM_ArrayItem = values(firstDim, secondDim + pointIndex - 1)
            End If
        Else
            On Error GoTo Failed
            GM_ArrayItem = values(firstDim + pointIndex - 1)
        End If
    Else
        If pointIndex <> 1 Then Err.Raise 9
        GM_ArrayItem = values
    End If
    Exit Function

Failed:
    Err.Raise 9
End Function

Private Sub GM_MapXY(ByVal xVal As Double, ByVal yVal As Double, _
    ByVal xMin As Double, ByVal xMax As Double, ByVal yMin As Double, ByVal yMax As Double, _
    ByVal leftPos As Double, ByVal topPos As Double, ByVal plotW As Double, ByVal plotH As Double, _
    ByVal reverseX As Boolean, ByVal reverseY As Boolean, ByRef px As Double, ByRef py As Double)
    Dim fx As Double, fy As Double
    fx = (xVal - xMin) / (xMax - xMin)
    fy = (yVal - yMin) / (yMax - yMin)
    If reverseX Then fx = 1# - fx
    If reverseY Then fy = 1# - fy
    px = leftPos + fx * plotW
    py = topPos + plotH - fy * plotH
End Sub

Private Function GM_GetDashStyle(ByVal styleName As String) As MsoLineDashStyle
    Select Case styleName
        Case "点線": GM_GetDashStyle = msoLineRoundDot
        Case "破線": GM_GetDashStyle = msoLineDash
        Case "一点鎖線": GM_GetDashStyle = msoLineDashDot
        Case "二点鎖線": GM_GetDashStyle = msoLineDashDotDot
        Case Else: GM_GetDashStyle = msoLineSolid
    End Select
End Function

Private Function GM_GetArrowStyle(ByVal styleName As String) As MsoArrowheadStyle
    Select Case styleName
        Case "三角": GM_GetArrowStyle = msoArrowheadTriangle
        Case "オープン": GM_GetArrowStyle = msoArrowheadOpen
        Case "ひし形": GM_GetArrowStyle = msoArrowheadDiamond
        Case "丸": GM_GetArrowStyle = msoArrowheadOval
        Case Else: GM_GetArrowStyle = msoArrowheadNone
    End Select
End Function
