VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmGraphManager
   Caption         =   "グラフ編集ツール - 第1版"
   ClientHeight    =   6300
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   10800
   StartUpPosition =   1
   Begin MSForms.Label lblCharts
      Caption         =   "対象グラフ（複数選択可）"
      Height          =   300
      Left            =   240
      Top             =   180
      Width           =   4500
   End
   Begin MSForms.ListBox lstCharts
      Height          =   2250
      Left            =   240
      Top             =   540
      Width           =   5100
      MultiSelect     =   1
      ColumnCount     =   3
      ColumnWidths    =   "3900 pt;0 pt;0 pt"
   End
   Begin MSForms.Label lblSeries
      Caption         =   "系列（複数選択可）"
      Height          =   300
      Left            =   5520
      Top             =   180
      Width           =   4500
   End
   Begin MSForms.ListBox lstSeries
      Height          =   2250
      Left            =   5520
      Top             =   540
      Width           =   5040
      MultiSelect     =   1
      ColumnCount     =   4
      ColumnWidths    =   "3900 pt;0 pt;0 pt;0 pt"
   End
   Begin MSForms.Label lblApply
      Caption         =   "選択した系列に一括適用する項目"
      Height          =   300
      Left            =   240
      Top             =   3060
      Width           =   6000
   End
   Begin MSForms.CheckBox chkLine
      Caption         =   "線の太さを変更"
      Height          =   300
      Left            =   300
      Top             =   3540
      Width           =   2400
      Value           =   -1
   End
   Begin MSForms.TextBox txtLineWeight
      Height          =   330
      Left            =   2820
      Top             =   3510
      Width           =   900
      Text            =   "1.5"
   End
   Begin MSForms.Label lblPt
      Caption         =   "pt"
      Height          =   300
      Left            =   3780
      Top             =   3540
      Width           =   450
   End
   Begin MSForms.CheckBox chkMarker
      Caption         =   "マーカーサイズを変更"
      Height          =   300
      Left            =   300
      Top             =   4020
      Width           =   2700
      Value           =   0
   End
   Begin MSForms.TextBox txtMarkerSize
      Height          =   330
      Left            =   2820
      Top             =   3990
      Width           =   900
      Text            =   "7"
   End
   Begin MSForms.Label lblSize
      Caption         =   "ポイント"
      Height          =   300
      Left            =   3780
      Top             =   4020
      Width           =   900
   End
   Begin MSForms.CommandButton cmdRefresh
      Caption         =   "一覧を更新"
      Height          =   420
      Left            =   240
      Top             =   4680
      Width           =   1500
   End
   Begin MSForms.CommandButton cmdSelectAllCharts
      Caption         =   "グラフ全選択"
      Height          =   420
      Left            =   1860
      Top             =   4680
      Width           =   1500
   End
   Begin MSForms.CommandButton cmdSelectAllSeries
      Caption         =   "系列全選択"
      Height          =   420
      Left            =   3480
      Top             =   4680
      Width           =   1500
   End
   Begin MSForms.CommandButton cmdApply
      Caption         =   "選択系列に適用"
      Height          =   480
      Left            =   5520
      Top             =   4680
      Width           =   2100
   End
   Begin MSForms.CommandButton cmdClose
      Caption         =   "閉じる"
      Height          =   480
      Left            =   7860
      Top             =   4680
      Width           =   1500
   End
   Begin MSForms.Label lblStatus
      Caption         =   "準備完了"
      Height          =   600
      Left            =   240
      Top             =   5400
      Width           =   10200
   End
End
Attribute VB_Name = "frmGraphManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLoading As Boolean

Private Sub UserForm_Initialize()
    Me.Caption = "グラフ編集ツール - 第1版"
    mLoading = True
    lstCharts.MultiSelect = fmMultiSelectMulti
    lstSeries.MultiSelect = fmMultiSelectMulti
    LoadCharts
    mLoading = False
    lblStatus.Caption = "グラフ一覧を読み込みました。対象グラフを選択してください。"
End Sub

Private Sub cmdRefresh_Click()
    LoadCharts
End Sub

Private Sub LoadCharts()
    Dim ws As Worksheet
    Dim co As ChartObject
    Dim n As Long

    mLoading = True
    lstCharts.Clear
    lstSeries.Clear

    For Each ws In ThisWorkbook.Worksheets
        For Each co In ws.ChartObjects
            lstCharts.AddItem GM_ChartCaption(ws, co)
            n = lstCharts.ListCount - 1
            lstCharts.List(n, 1) = ws.Name
            lstCharts.List(n, 2) = co.Name
        Next co
    Next ws

    mLoading = False
    lblStatus.Caption = "検出したグラフ数：" & lstCharts.ListCount & _
                        "　（ワークシート上の埋め込みグラフ）"
End Sub

Private Sub lstCharts_Change()
    If mLoading Then Exit Sub
    LoadSeriesForSelectedCharts
End Sub

Private Sub LoadSeriesForSelectedCharts()
    Dim i As Long, j As Long
    Dim wsName As String, coName As String
    Dim co As ChartObject
    Dim ser As Series
    Dim rowIndex As Long
    Dim seriesName As String

    mLoading = True
    lstSeries.Clear

    For i = 0 To lstCharts.ListCount - 1
        If lstCharts.Selected(i) Then
            wsName = CStr(lstCharts.List(i, 1))
            coName = CStr(lstCharts.List(i, 2))
            Set co = GM_GetChartObject(wsName, coName)

            If Not co Is Nothing Then
                For j = 1 To co.Chart.SeriesCollection.Count
                    Set ser = co.Chart.SeriesCollection(j)
                    seriesName = "(系列 " & j & ")"
                    On Error Resume Next
                    seriesName = CStr(ser.Name)
                    On Error GoTo 0

                    lstSeries.AddItem wsName & " | " & coName & " | " & seriesName
                    rowIndex = lstSeries.ListCount - 1
                    lstSeries.List(rowIndex, 1) = wsName
                    lstSeries.List(rowIndex, 2) = coName
                    lstSeries.List(rowIndex, 3) = CStr(j)
                Next j
            End If
        End If
    Next i

    mLoading = False
    lblStatus.Caption = "選択グラフの系列数：" & lstSeries.ListCount & _
                        "　変更したい系列を選択してください。"
End Sub

Private Sub cmdSelectAllCharts_Click()
    Dim i As Long
    mLoading = True
    For i = 0 To lstCharts.ListCount - 1
        lstCharts.Selected(i) = True
    Next i
    mLoading = False
    LoadSeriesForSelectedCharts
End Sub

Private Sub cmdSelectAllSeries_Click()
    Dim i As Long
    For i = 0 To lstSeries.ListCount - 1
        lstSeries.Selected(i) = True
    Next i
End Sub

Private Sub cmdApply_Click()
    Dim lineWeight As Double
    Dim markerSize As Long
    Dim i As Long, applied As Long, skipped As Long
    Dim wsName As String, coName As String
    Dim seriesIndex As Long
    Dim co As ChartObject
    Dim ser As Series
    Dim changedLine As Boolean, changedMarker As Boolean

    If Not chkLine.Value And Not chkMarker.Value Then
        MsgBox "変更する項目にチェックを入れてください。", vbInformation
        Exit Sub
    End If

    If chkLine.Value Then
        If Not IsNumeric(txtLineWeight.Text) Then
            MsgBox "線の太さは数値で入力してください。", vbExclamation
            Exit Sub
        End If
        lineWeight = CDbl(txtLineWeight.Text)
        If lineWeight <= 0 Or lineWeight > 10 Then
            MsgBox "線の太さは 0 より大きく 10 以下で指定してください。", vbExclamation
            Exit Sub
        End If
    End If

    If chkMarker.Value Then
        If Not IsNumeric(txtMarkerSize.Text) Then
            MsgBox "マーカーサイズは整数で入力してください。", vbExclamation
            Exit Sub
        End If
        markerSize = CLng(txtMarkerSize.Text)
        If markerSize < 2 Or markerSize > 72 Then
            MsgBox "マーカーサイズは 2～72 で指定してください。", vbExclamation
            Exit Sub
        End If
    End If

    If SelectedSeriesCount() = 0 Then
        MsgBox "変更する系列を選択してください。", vbInformation
        Exit Sub
    End If

    If MsgBox("選択した " & SelectedSeriesCount() & " 系列に変更を適用しますか？", _
              vbQuestion + vbYesNo) <> vbYes Then Exit Sub

    Application.ScreenUpdating = False
    On Error GoTo FatalError

    For i = 0 To lstSeries.ListCount - 1
        If lstSeries.Selected(i) Then
            wsName = CStr(lstSeries.List(i, 1))
            coName = CStr(lstSeries.List(i, 2))
            seriesIndex = CLng(lstSeries.List(i, 3))
            Set co = GM_GetChartObject(wsName, coName)

            changedLine = False
            changedMarker = False

            If Not co Is Nothing Then
                If seriesIndex <= co.Chart.SeriesCollection.Count Then
                    Set ser = co.Chart.SeriesCollection(seriesIndex)

                    If chkLine.Value Then
                        On Error Resume Next
                        Err.Clear
                        ser.Format.Line.Weight = lineWeight
                        changedLine = (Err.Number = 0)
                        Err.Clear
                        On Error GoTo FatalError
                    End If

                    If chkMarker.Value Then
                        On Error Resume Next
                        Err.Clear
                        ser.MarkerSize = markerSize
                        changedMarker = (Err.Number = 0)
                        Err.Clear
                        On Error GoTo FatalError
                    End If

                    If (Not chkLine.Value Or changedLine) And _
                       (Not chkMarker.Value Or changedMarker) Then
                        applied = applied + 1
                    Else
                        skipped = skipped + 1
                    End If
                Else
                    skipped = skipped + 1
                End If
            Else
                skipped = skipped + 1
            End If
        End If
    Next i

    Application.ScreenUpdating = True
    lblStatus.Caption = "処理完了：成功 " & applied & " 系列 / 対象外・失敗 " & skipped & _
                        " 系列。グラフ種類によりマーカー等に非対応の系列はスキップされます。"
    MsgBox lblStatus.Caption, vbInformation
    Exit Sub

FatalError:
    Application.ScreenUpdating = True
    MsgBox "処理中にエラーが発生しました。" & vbCrLf & _
           Err.Number & " : " & Err.Description, vbExclamation
End Sub

Private Function SelectedSeriesCount() As Long
    Dim i As Long
    For i = 0 To lstSeries.ListCount - 1
        If lstSeries.Selected(i) Then SelectedSeriesCount = SelectedSeriesCount + 1
    Next i
End Function

Private Sub cmdClose_Click()
    Unload Me
End Sub
