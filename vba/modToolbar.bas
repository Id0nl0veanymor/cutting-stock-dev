Attribute VB_Name = "modToolbar"
'*****************************************************************************
' modToolbar.bas  -  Excel 壳入口（顶部工具栏 + 单元格右键菜单）
'*****************************************************************************
' 交互形态完全对齐参考插件《阳光房易画》A1工具栏.bas：
'   - Auto_open 自动建顶部 CommandBar 工具栏（临时栏，关闭工作簿自动清理）；
'   - 单元格右键菜单首位加入口（原插件 CELL CommandBar 同款机制）；
'   - 按钮直连宏、一键即跑，无参数窗体——参数全部落在「参数」sheet，
'     与参考插件"数据即界面"的理念一致（它把参数写在代码常量与表格里）。
' 按钮职责：
'   「一键优化」= 读当前工作簿 → 调打包 exe → 写回三 sheet（主入口）
'   「停止计算」= taskkill 强杀子进程（停止即弃、不写回，对齐原程序 @0x471F34）
'   「参数设置」= 跳转到「参数」sheet（模式/锯缝/余料阈值/来料参数在此修改）
'   「使用说明」= MsgBox 简要说明（工作簿结构 + 参数在哪 + 输出在哪）
'*****************************************************************************

Option Explicit

Public Const TOOLBAR_NAME As String = "切割优化工具栏"

' ---------------------------------------------------------------------------
' Auto_open：打开工作簿时自动建工具栏 + 右键菜单入口（参考 A1工具栏.bas）
' ---------------------------------------------------------------------------
Public Sub Auto_open()
    On Error Resume Next
    Application.CommandBars(TOOLBAR_NAME).Delete
    On Error GoTo 0

    ' 顶部工具栏：参考 A1工具栏.bas——msoBarTop + 图标文字按钮
    With Application.CommandBars.Add(TOOLBAR_NAME, msoBarTop, , True)
        .Visible = True
        With .Controls.Add(msoControlButton)
            .FaceId = 186                    ' 执行类图标
            .Caption = "一键优化"
            .Style = msoButtonIconAndCaption
            .OnAction = "一键优化"
            .TooltipText = "对「型材需求」表数据执行切割优化，写回优化方案/提料单/汇总与告警"
        End With
        With .Controls.Add(msoControlButton)
            .FaceId = 2151                   ' 停止类图标
            .Caption = "停止计算"
            .Style = msoButtonIconAndCaption
            .OnAction = "停止计算"
            .TooltipText = "终止计算进程（停止即弃、不写回，同原程序）"
        End With
        With .Controls.Add(msoControlButton)
            .FaceId = 488                    ' 设置类图标
            .Caption = "参数设置"
            .Style = msoButtonIconAndCaption
            .OnAction = "打开参数表"
            .TooltipText = "打开「参数」表修改模式/锯缝/余料阈值/来料参数"
        End With
        With .Controls.Add(msoControlButton)
            .FaceId = 48                     ' 问号类图标
            .Caption = "使用说明"
            .Style = msoButtonIconAndCaption
            .OnAction = "使用说明"
            .TooltipText = "简要使用说明"
        End With
    End With

    ' 单元格右键菜单入口（原插件 CELL CommandBar 同款）
    On Error Resume Next
    Application.CommandBars("Cell").Controls("一键优化").Delete
    On Error GoTo 0
    Dim ctx As Object
    Set ctx = Application.CommandBars("Cell").Controls.Add(Before:=1)
    With ctx
        .Caption = "一键优化"
        .BeginGroup = True
        .FaceId = 186
        .Style = msoButtonIconAndCaption
        .OnAction = "一键优化"
    End With
End Sub

' ---------------------------------------------------------------------------
' Auto_close：清理工具栏与右键菜单（无残留）
' ---------------------------------------------------------------------------
Public Sub Auto_close()
    On Error Resume Next
    Application.CommandBars(TOOLBAR_NAME).Delete
    Application.CommandBars("Cell").Controls("一键优化").Delete
    On Error GoTo 0
End Sub

' ---------------------------------------------------------------------------
' 打开参数表：激活「参数」sheet 并选中值列（参数即界面，参考插件同理念）
' ---------------------------------------------------------------------------
Public Sub 打开参数表()
    On Error GoTo fail
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(modConfig.SHEET_PARAMS)
    ws.Activate
    ws.Range("A1").Select
    MsgBox "在此表 B 列修改参数后，点工具栏「一键优化」即可。" & vbCrLf & vbCrLf & _
           "模式：spec=规格选型 / fixed=固定来料 / variable=可变来料", _
           vbInformation, modConfig.APP_TITLE
    Exit Sub
fail:
    Dim d As String
    d = Err.Description
    MsgBox "找不到「" & modConfig.SHEET_PARAMS & "」表：" & d, vbExclamation, modConfig.APP_TITLE
End Sub

' ---------------------------------------------------------------------------
' 使用说明：MsgBox 简要说明（参考插件式轻提示，不弹窗体）
' ---------------------------------------------------------------------------
Public Sub 使用说明()
    Dim s As String
    s = "【切割优化 V2010 二创 · Excel 壳】" & vbCrLf & vbCrLf & _
        "工具栏位置：Excel 2007 以后顶部工具栏显示在「加载项」选项卡内；" & vbCrLf & _
        "单元格右键菜单首位也有「一键优化」入口。" & vbCrLf & vbCrLf & _
        "1. 在「型材需求」表填入：型材编号/名称/规格/切割长度/数量/角度/颜色（来料规格可留空）；" & vbCrLf & _
        "2. 需要调整模式或参数时点「参数设置」；" & vbCrLf & _
        "3. 点「一键优化」开始计算，进度显示在状态栏；" & vbCrLf & _
        "4. 点「停止计算」可随时终止（停止即弃、不写回）；" & vbCrLf & _
        "5. 结果写回三个表：优化方案 / 提料单 / 汇总与告警。" & vbCrLf & vbCrLf & _
        "前提：本工作簿与「" & modConfig.EXE_FILE_NAME & "」在同一目录。"
    MsgBox s, vbInformation, modConfig.APP_TITLE
End Sub
