Attribute VB_Name = "modGraphManager"
Option Explicit

'============================================================
' グラフ編集ツール 第1版
' Excel 2016対応
'============================================================

Public Sub グラフ編集ツールを起動()
    On Error GoTo EH
    frmGraphManager.Show vbModeless
    Exit Sub
EH:
    MsgBox "グラフ編集ツールを起動できませんでした。" & vbCrLf & _
           Err.Number & " : " & Err.Description, vbExclamation
End Sub

Public Function GM_GetChartObject(ByVal wsName As String, _
                                  ByVal chartName As String) As ChartObject
    Dim ws As Worksheet
    On Error GoTo EH
    Set ws = ThisWorkbook.Worksheets(wsName)
    Set GM_GetChartObject = ws.ChartObjects(chartName)
    Exit Function
EH:
    Set GM_GetChartObject = Nothing
End Function

Public Function GM_ChartCaption(ByVal ws As Worksheet, _
                                ByVal co As ChartObject) As String
    Dim s As String
    s = ws.Name & "  |  " & co.Name
    On Error Resume Next
    If co.Chart.HasTitle Then
        If Len(co.Chart.ChartTitle.Text) > 0 Then
            s = s & "  [" & co.Chart.ChartTitle.Text & "]"
        End If
    End If
    On Error GoTo 0
    GM_ChartCaption = s
End Function
