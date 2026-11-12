Attribute VB_Name = "modToolbar"
'*****************************************************************************
' modToolbar.bas  -  Excel 壳：顶部工具栏 + 单元格右键菜单入口（面板形态）
'*****************************************************************************
' 形态对齐原 VBA 插件「阳光房易画」A1工具栏.bas：
'   - Auto_open 自动建顶部 CommandBar 工具栏（免安装按钮，打开工作簿即有）；
'   - 单元格右键菜单加「优化面板」入口；
'   - Auto_close 清理（不留垃圾工具栏）。
' 按钮职责：
'   「优化面板」= 主入口，弹出 frm优化面板（参数控件 + 进度条 + 开始/停止）；
'   「一键优化」= 按当前参数（面板/「参数」sheet）直接跑完整流程；
'   「停止计算」= taskkill 强杀求解进程（停止即弃，不写回）。
'*****************************************************************************

Option Explicit

Public Const TOOLBAR_NAME As String = "切割优化二创"

' ---------------------------------------------------------------------------
' Auto_open：工作簿打开时自动建工具栏与右键菜单（原插件同款机制）
' ---------------------------------------------------------------------------
Public Sub Auto_open()
    On Error Resume Next
    Application.CommandBars(TOOLBAR_NAME).Delete
    On Error GoTo 0

    ' 顶部工具栏（参考 A1工具栏.bas：msoBarTop + 图标文字按钮）
    With Application.CommandBars.Add(TOOLBAR_NAME, msoBarTop, , True)
        .Visible = True
        With .Controls.Add(msoControlButton)
            .FaceId = 488                    ' 计算器类图标
            .Caption = "优化面板"
            .Style = msoButtonIconAndCaption
            .OnAction = "显示优化面板"
            .TooltipText = "打开参数与进度面板（主入口）"
        End With
        With .Controls.Add(msoControlButton)
            .FaceId = 186                    ' 快速执行类图标
            .Caption = "一键优化"
            .Style = msoButtonIconAndCaption
            .OnAction = "一键优化"
            .TooltipText = "按当前参数直接优化（等价面板内「开始优化」）"
        End With
        With .Controls.Add(msoControlButton)
            .FaceId = 2151                   ' 停止类图标
            .Caption = "停止计算"
            .Style = msoButtonIconAndCaption
            .OnAction = "停止计算"
            .TooltipText = "终止求解进程（停止即弃，不写回）"
        End With
    End With

    ' 单元格右键菜单入口（原插件 CELL CommandBar 同款）
    On Error Resume Next
    Application.CommandBars("Cell").Controls("优化面板").Delete
    On Error GoTo 0
    Dim ctx As Object
    Set ctx = Application.CommandBars("Cell").Controls.Add(Before:=1)
    With ctx
        .Caption = "优化面板"
        .BeginGroup = True
        .FaceId = 488
        .Style = msoButtonIconAndCaption
        .OnAction = "显示优化面板"
    End With
End Sub

' ---------------------------------------------------------------------------
' Auto_close：清理自建工具栏与右键菜单
' ---------------------------------------------------------------------------
Public Sub Auto_close()
    On Error Resume Next
    Application.CommandBars(TOOLBAR_NAME).Delete
    Application.CommandBars("Cell").Controls("优化面板").Delete
    On Error GoTo 0
End Sub

' ---------------------------------------------------------------------------
' 显示优化面板：弹出非模式窗体（可边看表格边计算，停止按钮常在手边）
' ---------------------------------------------------------------------------
Public Sub 显示优化面板()
    On Error GoTo fail
    frm优化面板.Show vbModeless
    Exit Sub
fail:
    Dim d As String
    d = Err.Description
    MsgBox "面板无法打开：" & d & vbCrLf & vbCrLf & _
           "请确认已按导入说明导入「frm优化面板」窗体。", _
           vbExclamation, modConfig.APP_TITLE
End Sub
