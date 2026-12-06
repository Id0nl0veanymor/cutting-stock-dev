Attribute VB_Name = "modContext"
'*****************************************************************************
' modContext.bas - 加载项上下文：定位当前用户工作簿（而不是加载项自身）
'*****************************************************************************
' 背景：本工具以 .xlam 加载项分发，ThisWorkbook 指向加载项；
'       用户的数据/输出都在 ActiveWorkbook（当前打开的工作簿）。
'       所有数据层模块统一通过 TargetWb() 取用户工作簿。
'*****************************************************************************

Option Explicit

Private mOverrideWb As Workbook

Public Function TargetWb() As Workbook
    Dim wb As Workbook

    If Not mOverrideWb Is Nothing Then
        Set TargetWb = mOverrideWb
        Exit Function
    End If

    On Error Resume Next
    Set wb = ActiveWorkbook
    On Error GoTo 0

    ' 活动工作簿缺失、是加载项自身、或是「全局配置表」：改找第一个业务工作簿
    If wb Is Nothing Then
        Set wb = FirstBusinessWb()
    ElseIf IsAddinWb(wb) Or IsConfigWb(wb) Then
        Set wb = FirstBusinessWb()
    End If

    If wb Is Nothing Then Set wb = ThisWorkbook
    Set TargetWb = wb
End Function

Private Function IsAddinWb(ByVal wb As Workbook) As Boolean
    IsAddinWb = (StrComp(wb.FullName, ThisWorkbook.FullName, vbTextCompare) = 0)
End Function

' 全局配置表不是业务工作簿：从面板「打开配置表」后不应被当成优化目标
Private Function IsConfigWb(ByVal wb As Workbook) As Boolean
    Dim p As String

    IsConfigWb = False
    On Error Resume Next
    p = wb.FullName
    If Len(p) = 0 Then Exit Function
    IsConfigWb = (StrComp(p, modGlobalConfig.PrimaryPath(), vbTextCompare) = 0) Or _
                 (StrComp(p, modGlobalConfig.MirrorPath(), vbTextCompare) = 0)
    On Error GoTo 0
End Function

Private Function FirstBusinessWb() As Workbook
    Dim i As Long
    Dim wb As Workbook

    For i = 1 To Application.Workbooks.Count
        Set wb = Application.Workbooks(i)
        If Not IsAddinWb(wb) Then
            If Not IsConfigWb(wb) Then
                Set FirstBusinessWb = wb
                Exit Function
            End If
        End If
    Next i
End Function

Public Function IsTargetAddin() As Boolean
    On Error Resume Next
    IsTargetAddin = (StrComp(TargetWb().FullName, ThisWorkbook.FullName, vbTextCompare) = 0)
    On Error GoTo 0
End Function


' 运行期上下文：StartOptimize 时锁定用户工作簿，FinishOptimize 时释放。
' 防止用户在长任务期间切换工作簿后，结果写到错误的工作簿。
Public Sub PushTargetWb(ByVal wb As Workbook)
    Set mOverrideWb = wb
End Sub

Public Sub PopTargetWb()
    Set mOverrideWb = Nothing
End Sub
