Attribute VB_Name = "modBgApp"
'*****************************************************************************
' modBgApp.bas - 常驻隐藏 Excel 实例：后台簿（契约簿 / 全局配置只读）
'*****************************************************************************
' T30（2026-12-05 真机反馈：点击优化仍有一次窗口焦点退让）
' 根因：主实例内 Workbooks.Add/Open 会创建并激活新的顶层工作簿窗口；
'   立即 Visible=False 虽不再闪现，但“隐藏当前前台窗口”会让 Windows 按
'   Z 序把前台交给下层窗口（常是资源管理器）。
' 方案：后台簿全部移入 Visible=False 的独立 Excel 实例——该实例不创建
'   桌面可见顶层窗口，主实例零窗口事件、零前台交接。
' 生命周期：首次使用时懒创建；加载项关闭（modPanel.AddinClose）时 Quit。
' 回退：创建失败返回 Nothing，调用方保持原有主实例路径（功能不中断）。
'*****************************************************************************

Option Explicit

Private mApp As Object
Public gLastError As String          ' 最近一次创建失败原因（诊断用）

' 最近一次创建失败原因（空 = 无失败）
Public Function LastError() As String
    LastError = gLastError
End Function

' 获取常驻隐藏实例。失败返回 Nothing（调用方必须判空并回退）。
Public Function BgApp() As Object
    Dim app As Object

    On Error GoTo fail
    If Not mApp Is Nothing Then
        Set BgApp = mApp
        Exit Function
    End If

    gLastError = ""
    Set app = CreateObject("Excel.Application")
    app.Visible = False
    app.DisplayAlerts = False
    app.ScreenUpdating = False
    app.EnableEvents = False
    app.Interactive = False
    app.AskToUpdateLinks = False
    ' 注：空实例下设置 Application.Calculation 会抛 1004（实测），
    ' 后台只搬值不写公式，保持默认计算模式即可。

    Set mApp = app
    Set BgApp = mApp
    Exit Function

fail:
    gLastError = CStr(Err.Number) & ": " & Err.Description
    Set mApp = Nothing
    Set BgApp = Nothing
End Function

' 实例是否存活（自动化测试/诊断用）
Public Function BgAlive() As Boolean
    On Error Resume Next
    BgAlive = Not (mApp Is Nothing)
    On Error GoTo 0
End Function

' 释放隐藏实例（AddinClose 调用；任何异常都不允许阻断加载项关闭）
Public Sub ReleaseBgApp()
    On Error Resume Next
    If mApp Is Nothing Then Exit Sub
    mApp.DisplayAlerts = False
    mApp.Quit
    Set mApp = Nothing
    On Error GoTo 0
End Sub
