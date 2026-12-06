Attribute VB_Name = "modNotify"
'*****************************************************************************
' modNotify.bas - 统一消息出口（消除优化流程中的模态弹窗）
'*****************************************************************************
' 设计：优化执行期间 gSilent=True，所有提示只走
'       ① StatusBar  ② 面板日志（面板已打开时）
'       —— 一律不弹 MsgBox，不打断用户、不遮挡 Excel。
' 优化流程之外（配置中心/新建模板等）保持原有模态提示，语义不变。
'*****************************************************************************

Option Explicit

' True = 当前处于「静默期」（优化执行中），禁止模态弹窗
Public gSilent As Boolean

' 统一提示：静默期不弹窗，非静默期保持原 MsgBox 行为
Public Sub Notify(ByVal msg As String, _
                  Optional ByVal level As VbMsgBoxStyle = vbExclamation, _
                  Optional ByVal title As String = "")
    Dim t As String
    t = title
    If Len(t) = 0 Then t = modConfig.APP_TITLE

    On Error Resume Next
    Application.StatusBar = t & "：" & Replace(msg, vbCrLf, " ")
    If gSilent Then modPanel.AppendLogToPanel msg
    On Error GoTo 0

    If Not gSilent Then MsgBox msg, level, t
End Sub

' 进入/退出静默期
Public Sub SilentOn()
    gSilent = True
End Sub

Public Sub SilentOff()
    gSilent = False
End Sub
