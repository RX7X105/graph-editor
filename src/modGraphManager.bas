Attribute VB_Name = "modGraphManager"
Option Explicit

' Workbook currently being edited by Graph Editor.
' The form captures this reference when it opens, so changing the active
' workbook while the modeless form is open does not redirect operations.
Public GM_TargetWorkbook As Workbook
Public GM_FormIsOpen As Boolean

' Start the Graph Editor for the active workbook.
Public Sub GraphEditor_Launch()
    Dim targetBook As Workbook
    On Error GoTo EH

    If ThisWorkbook.IsAddin Then
        ' Add-in mode: edit the active workbook, never the add-in itself.
        Set targetBook = Application.ActiveWorkbook
        If targetBook Is Nothing Then
            MsgBox "No editable workbook is active. Open the workbook to edit and try again.", vbInformation
            Exit Sub
        End If
        If targetBook Is ThisWorkbook Or targetBook.IsAddin Then
            MsgBox "Activate a regular workbook before starting Graph Editor.", vbInformation
            Exit Sub
        End If
    Else
        ' Embedded mode: edit the workbook that contains this macro.
        Set targetBook = ThisWorkbook
        If targetBook.IsAddin Then
            MsgBox "The host workbook cannot be used as an editing target.", vbInformation
            Exit Sub
        End If
    End If

    ' Keep a single editor window. Reopening from another workbook retargets it.
    If GM_FormIsOpen Then Unload frmGraphManager
    Set GM_TargetWorkbook = targetBook
    frmGraphManager.Show vbModeless
    Exit Sub

EH:
    MsgBox "Unable to start Graph Editor." & vbCrLf & _
           Err.Number & " : " & Err.Description, vbExclamation
End Sub

' Get a chart from the explicitly selected target workbook.
Public Function GM_GetChartObject(ByVal targetBook As Workbook, _
                                  ByVal wsName As String, _
                                  ByVal chartName As String) As ChartObject
    Dim ws As Worksheet
    On Error GoTo EH
    If targetBook Is Nothing Then Exit Function
    Set ws = targetBook.Worksheets(wsName)
    Set GM_GetChartObject = ws.ChartObjects(chartName)
    Exit Function
EH:
    Set GM_GetChartObject = Nothing
End Function

' Build the caption displayed in the chart list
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
