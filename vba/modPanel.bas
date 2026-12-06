Attribute VB_Name = "modPanel"
'*****************************************************************************
' modPanel.bas - Excel 加载项面板：参数、一键优化/重新优化、中断、进度
'*****************************************************************************
' 形态：单个 .xlam 加载项 + 无模式 UserForm(frmOptimize)。
'   - 打开 Excel 即出现「切割优化」工具栏与面板，可随时关闭/重开；
'   - 面板参数自动写回「参数」表，保持与 A 通道 CLI 的参数口径一致；
'   - 一键优化/重新优化：读当前工作簿 → 调 exe → 进度轮询 → 写回三 sheet；
'   - 中断：taskkill 终止子进程，停止即弃、不写回（对齐原程序）；
'   - 查看结果：直接跳到「优化方案」；参数表/使用说明一键到达。
' 所有数据读写都走 modContext.TargetWb()，加载项自身不保存业务数据。
'*****************************************************************************

Option Explicit

Public Const PANEL_TITLE As String = "切割优化 V2010 二创"
Private Const TOOLBAR_NAME As String = "切割优化面板"

Private mRunning As Boolean
Private mWarnCount As Long
Public gLastMessage As String
Public gLastRunOk As Boolean    ' 最近一次优化是否成功（Ribbon 标签切换用）

' ---------------------------------------------------------------------------
' 加载项生命周期
' ---------------------------------------------------------------------------
Public Sub AddinOpen()
    ' Ribbon 为主界面：启动只建工具栏入口，不自动弹出面板（用户 2026-11-13 定稿）
    On Error Resume Next
    CreateToolbar
    ' 首次运行自动建立全局配置表并双份同步；已存在时只做较新覆盖较旧
    modGlobalConfig.EnsureExists
    On Error GoTo 0
End Sub

Public Sub AddinClose()
    On Error Resume Next
    If modRunner.gPid > 0 Then modRunner.StopOptimize
    Unload frmOptimize
    RemoveToolbar
    modBgApp.ReleaseBgApp          ' T30：释放常驻隐藏实例，避免 Excel 进程残留
    Application.StatusBar = False
    On Error GoTo 0
End Sub

Public Sub ShowPanel()
    On Error Resume Next
    frmOptimize.Show vbModeless
    On Error GoTo 0
End Sub

Public Function PanelVisible() As Boolean
    On Error Resume Next
    PanelVisible = frmOptimize.Visible
    On Error GoTo 0
End Function

Public Function IsRunning() As Boolean
    IsRunning = (modRunner.gPid > 0)
End Function

' ---------------------------------------------------------------------------
' 工具栏 + 单元格右键菜单
' ---------------------------------------------------------------------------
Public Sub CreateToolbar()
    Dim cb As Object
    Dim b As Object
    Dim ctx As Object

    On Error Resume Next
    Application.CommandBars(TOOLBAR_NAME).Delete
    On Error GoTo 0

    Set cb = Application.CommandBars.Add(TOOLBAR_NAME, msoBarTop, , True)
    cb.Visible = True

    Set b = cb.Controls.Add(msoControlButton)
    b.FaceId = 186
    b.Caption = "打开面板"
    b.Style = msoButtonIconAndCaption
    b.OnAction = "modPanel.ShowPanel"
    b.ToolTipText = "打开切割优化面板"

    Set b = cb.Controls.Add(msoControlButton)
    b.FaceId = 186
    b.Caption = "一键优化"
    b.Style = msoButtonIconAndCaption
    b.OnAction = "modPanel.ToolbarOptimize"
    b.ToolTipText = "对当前工作簿执行优化"

    Set b = cb.Controls.Add(msoControlButton)
    b.FaceId = 2151
    b.Caption = "中断"
    b.Style = msoButtonIconAndCaption
    b.OnAction = "modPanel.ToolbarStop"
    b.ToolTipText = "终止当前计算（停止即弃、不写回）"

    On Error Resume Next
    Application.CommandBars("Cell").Controls("切割优化面板").Delete
    On Error GoTo 0
    Set ctx = Application.CommandBars("Cell").Controls.Add(Before:=1)
    ctx.Caption = "切割优化面板"
    ctx.OnAction = "modPanel.ShowPanel"
    ctx.BeginGroup = True
End Sub

Public Sub RemoveToolbar()
    On Error Resume Next
    Application.CommandBars(TOOLBAR_NAME).Delete
    Application.CommandBars("Cell").Controls("切割优化面板").Delete
    On Error GoTo 0
End Sub

Public Sub ToolbarOptimize()
    ShowPanel
    StartRun frmOptimize
End Sub

Public Sub ToolbarStop()
    modRunner.StopOptimize
    Application.StatusBar = PANEL_TITLE & "：正在中断…"
End Sub

' ---------------------------------------------------------------------------
' 面板初始化 / 参数同步
' ---------------------------------------------------------------------------
Public Sub InitForm(frm As Object)
    mRunning = False
    mWarnCount = 0
    StyleForm frm

    frm.Caption = PANEL_TITLE

    frm.btnOptimize.Caption = "一键优化"
    frm.btnStop.Enabled = False
    frm.lblProgress.Width = 0
    frm.lblStatus.Caption = "就绪：点「一键优化」开始（参数在配置中心维护）"
    frm.txtLog.text = "提示：本面板读取当前工作簿的「型材需求」，结果写入「优化方案 / 提料单 / 汇总与告警」。"
End Sub

Public Sub StyleForm(frm As Object)
    On Error Resume Next
    frm.Font.Name = "微软雅黑"
    frm.Font.Size = 9
    frm.lblTitle.Font.Name = "微软雅黑"
    frm.lblTitle.Font.Size = 14
    frm.lblTitle.Font.Bold = True
    frm.lblHint.Font.Size = 8
    frm.btnOptimize.Font.Size = 10
    frm.btnOptimize.Font.Bold = True
    frm.txtLog.Font.Size = 9
    On Error GoTo 0
End Sub

Public Sub EnsureParamsSheet()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = TargetWb().Worksheets(modConfig.SHEET_PARAMS)
    On Error GoTo 0
    If ws Is Nothing Then
        On Error Resume Next
        Set ws = TargetWb().Worksheets.Add(After:=TargetWb().Worksheets(TargetWb().Worksheets.Count))
        ws.Name = modConfig.SHEET_PARAMS
        On Error GoTo 0
    End If
    If Not ws Is Nothing Then
        If Len(Trim$(CStr(ws.Cells(1, 1).value))) = 0 Then SeedParamsSheet ws
    End If
End Sub

' 参数表为空时写入表头与全部默认值，保证「配置表」可见可改
Private Sub SeedParamsSheet(ByVal ws As Worksheet)
    modGlobalConfig.SeedParamsSheet ws
End Sub

' 一键创建/定位工作簿级配置表（参数 / 规格库 / 米重表）
Public Sub ShowConfigSheets()
    Dim wb As Workbook
    Dim created As String

    If IsTargetAddin() Then
        modNotify.Notify "请先打开一个业务工作簿。", vbExclamation, PANEL_TITLE
        Exit Sub
    End If
    Set wb = TargetWb()
    created = ""

    If Not HasSheet(wb, modConfig.SHEET_PARAMS) Then created = created & "「参数」 "
    If Not HasSheet(wb, modConfig.SHEET_SPEC_LIB) Then created = created & "「规格库」 "
    If Not HasSheet(wb, modConfig.SHEET_WEIGHT) Then created = created & "「米重表」 "

    EnsureConfigSheets

    If HasSheet(wb, modConfig.SHEET_PARAMS) Then wb.Worksheets(modConfig.SHEET_PARAMS).Activate

    If Len(created) = 0 Then
        modNotify.Notify "配置表已存在：参数 / 规格库 / 米重表。" & vbCrLf & _
               "规格库与米重表按「型材规格」匹配；缺表时来料按默认 6000 处理。", _
               vbInformation, PANEL_TITLE
    Else
        modNotify.Notify "已创建：" & created & vbCrLf & vbCrLf & _
               "参数：A 列参数名 / B 列值" & vbCrLf & _
               "规格库：型材规格 / 来料长度 / 状态（在售|断货）/ 备注 / 新增" & vbCrLf & _
               "米重表：型材规格 / 米重（kg/m）", vbInformation, PANEL_TITLE
    End If
End Sub

' 无交互补齐三张配置表（内部与测试调用）
Public Sub EnsureConfigSheets()
    Dim wb As Workbook
    If IsTargetAddin() Then Exit Sub
    Set wb = TargetWb()
    EnsureParamsSheet
    If Not HasSheet(wb, modConfig.SHEET_SPEC_LIB) Then EnsureSpecLib wb
    If Not HasSheet(wb, modConfig.SHEET_WEIGHT) Then EnsureWeightSheet wb
End Sub

Private Function HasSheet(ByVal wb As Workbook, ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0
    HasSheet = Not (ws Is Nothing)
End Function

Private Sub EnsureSpecLib(ByVal wb As Workbook)
    Dim ws As Worksheet
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = modConfig.SHEET_SPEC_LIB
    modGlobalConfig.SeedSpecLibSheet ws
End Sub

Private Sub EnsureWeightSheet(ByVal wb As Workbook)
    Dim ws As Worksheet
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = modConfig.SHEET_WEIGHT
    modGlobalConfig.SeedWeightSheet ws
End Sub

' ---------------------------------------------------------------------------
' 校验
' ---------------------------------------------------------------------------
' 参数编辑已移至配置中心（用户 2026-11-28）：面板不再承载参数读取/校验/回写，
' 优化一律按 当前工作簿参数表 → 全局配置 → 内置默认 的取值结果执行。

' ---------------------------------------------------------------------------
' 运行 / 中断 / 收尾
' ---------------------------------------------------------------------------
Public Sub StartRun(frm As Object)
    Dim inputPath As String
    Dim rc As Long
    Dim t0 As Single
    Dim elapsed As Single
    Dim msg As String

    modNotify.SilentOn
    If IsTargetAddin() Then
        modNotify.Notify "请先打开一个业务工作簿，再执行优化。", vbExclamation, PANEL_TITLE
        modNotify.SilentOff
        Exit Sub
    End If
    If modRunner.gPid > 0 Then
        If Not modRunner.ProcessAlive(modRunner.gPid) Then
            modRunner.gPid = 0
        Else
            modNotify.Notify "求解进程尚在运行，请等待完成或点「中断」。", vbExclamation, PANEL_TITLE
            modNotify.SilentOff
            Exit Sub
        End If
    End If
    mWarnCount = 0
    frm.txtLog.text = ""
    frm.lblProgress.Width = 0
    frm.lblStatus.Caption = "正在准备…"
    SetRunning frm, True

    inputPath = modData.StartOptimize()
    If Len(inputPath) = 0 Then
        modNotify.SilentOff
        SetRunning frm, False
        frm.lblStatus.Caption = "未启动"
        AppendLog frm, "启动失败：请检查「型材需求」数据、参数，以及求解程序是否在工作簿/加载项/AddIns 目录。"
        Application.ScreenUpdating = True
        Exit Sub
    End If

    t0 = Timer
    Do
        rc = modRunner.WaitStep()
        UpdateProgress frm
        DoEvents
        If rc < 0 Then
            elapsed = Timer - t0
            If elapsed < 0 Then elapsed = elapsed + 86400!
            If elapsed > modConfig.RUN_TIMEOUT_SEC Then
                modRunner.StopOptimize
                rc = 3
            End If
        End If
    Loop While rc < 0

    msg = modData.FinishOptimize(rc)
    Application.ScreenUpdating = True
    Application.StatusBar = False
    SetRunning frm, False

    If rc = 0 And Len(msg) = 0 Then
        frm.btnOptimize.Caption = "重新优化"
        frm.lblStatus.Caption = "完成"
        AppendLog frm, "优化完成。结果已写入：优化方案 / 提料单 / 汇总与告警"
        AppendWarnings frm
        UpdateProgress frm
    Else
        frm.lblStatus.Caption = "未完成"
        AppendLog frm, msg
        AppendWarnings frm
    End If

    gLastRunOk = (rc = 0 And Len(msg) = 0)
    modNotify.SilentOff
    modRibbon.RefreshRibbon
End Sub

Public Sub StopRun(frm As Object)
    If modRunner.gPid > 0 Then
        modRunner.StopOptimize
        frm.lblStatus.Caption = "正在中断…"
        AppendLog frm, "已发送中断请求，等待求解进程退出…"
    Else
        frm.lblStatus.Caption = "当前没有运行中的计算"
    End If
End Sub

Public Sub SetRunning(frm As Object, ByVal running As Boolean)
    mRunning = running
    frm.btnOptimize.Enabled = Not running
    frm.btnStop.Enabled = running
    frm.btnParams.Enabled = Not running
End Sub

Public Sub UpdateProgress(frm As Object)
    Dim pct As Double

    On Error Resume Next
    If modRunner.gProgValid Then
        pct = modRunner.gProgPercent
        If pct < 0 Then pct = 0
        If pct > 100 Then pct = 100
        frm.lblProgress.Width = Int(frm.lblProgressBg.Width * pct / 100)
        frm.lblStatus.Caption = "组 " & CStr(modRunner.gProgGroup) & "/" & CStr(modRunner.gProgGroupTotal) & _
                                "   " & Format$(pct, "0.0") & "%   " & _
                                CStr(modRunner.gProgDone) & "/" & CStr(modRunner.gProgTotal)
    End If
    AppendWarnings frm
    On Error GoTo 0
End Sub

Public Sub AppendWarnings(frm As Object)
    Dim i As Long
    On Error Resume Next
    If modRunner.gWarnings Is Nothing Then Exit Sub
    For i = mWarnCount + 1 To modRunner.gWarnings.Count
        AppendLog frm, "[告警] " & CStr(modRunner.gWarnings(i))
    Next i
    mWarnCount = modRunner.gWarnings.Count
    On Error GoTo 0
End Sub

' 供 modNotify 使用：面板已显示时把消息追加到日志框（非模态，不弹窗）
Public Sub AppendLogToPanel(ByVal s As String)
    On Error Resume Next
    If frmOptimize.Visible Then AppendLog frmOptimize, s
    On Error GoTo 0
End Sub

Public Sub AppendLog(frm As Object, ByVal s As String)
    If Len(s) = 0 Then Exit Sub
    On Error Resume Next
    frm.txtLog.text = frm.txtLog.text & s & vbCrLf
    frm.txtLog.SelStart = Len(frm.txtLog.text)
    On Error GoTo 0
End Sub

' ---------------------------------------------------------------------------
' 面板按钮
' ---------------------------------------------------------------------------
Public Sub ShowParams(Optional ByVal frm As Object)
    Dim ws As Worksheet
    If IsTargetAddin() Then
        modNotify.Notify "请先打开一个业务工作簿。", vbExclamation, PANEL_TITLE
        Exit Sub
    End If
    EnsureParamsSheet
    On Error Resume Next
    Set ws = TargetWb().Worksheets(modConfig.SHEET_PARAMS)
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    ws.Activate
End Sub

Public Sub ShowResult(Optional ByVal frm As Object)
    Dim ws As Worksheet
    If IsTargetAddin() Then
        modNotify.Notify "请先打开一个业务工作簿。", vbExclamation, PANEL_TITLE
        Exit Sub
    End If
    On Error Resume Next
    Set ws = TargetWb().Worksheets(modConfig.SHEET_PLAN)
    On Error GoTo 0
    If ws Is Nothing Then
        modNotify.Notify "尚未生成「" & modConfig.SHEET_PLAN & "」表，请先执行一次优化。", _
               vbInformation, PANEL_TITLE
        Exit Sub
    End If
    ws.Activate
End Sub

Public Sub ShowHelp(Optional ByVal frm As Object)
    Dim s As String
    s = "【切割优化 V2010 二创 · 使用说明】" & vbCrLf & vbCrLf & _
        "一、配置在哪、谁优先" & vbCrLf & _
        "  优先级：当前工作簿 → 全局配置 → 内置默认（逐表、逐参数判断）。" & vbCrLf & _
        "  1) 全局配置表：%APPDATA%\切割优化V2010\全局配置.xlsx；" & vbCrLf & _
        "     首次运行自动建立（含 参数 / 规格库 / 米重表），并在加载项目录留一份同名镜像；" & vbCrLf & _
        "  2) 工作簿里有「参数 / 规格库 / 米重表」时用工作簿的，缺的项才回退全局；" & vbCrLf & _
        "  3) 都没有才用内置默认（规格选型 / 锯缝 5 / 余料 500 等）。" & vbCrLf & _
        "  规格库：一行 = 一个规格 × 一个来料长度，同一规格可登记多行（6000/4800…）；" & vbCrLf & _
        "  米重表按规格唯一；断货按行剔除。" & vbCrLf & vbCrLf & _
        "二、改了要不要保存" & vbCrLf & _
        "  点「配置中心」→ 改完点「保存全局配置」= 写入全局配置表（两份同步），长期有效，直到下次修改；" & vbCrLf & _
        "  没保存就关窗 = 会提示 是/否/取消，选「否」丢弃本次修改（工作簿里的表不受影响）；" & vbCrLf & _
        "  「应用到当前工作簿」= 只写当前工作簿（缺表则新建），不改全局配置；" & vbCrLf & _
        "  也可直接打开全局配置表改单元格，保存该 xlsx 即生效；两份文件按修改时间取新的。" & vbCrLf & vbCrLf & _
        "三、优化流程" & vbCrLf & _
        "  1. 准备输入表「型材需求」或「型材汇总」：" & vbCrLf & _
        "     型材编号 / 型材名称 / 切割长度 / 型材数量 / 切割角度 / 型材颜色（型材规格、来料规格可选）；" & vbCrLf & _
        "     可选第 7 列「优化模式」：留空=跟随全局（默认 规格选型），" & vbCrLf & _
        "     也可单独填 规格选型 / 固定 / 可变 让该组用指定方式求解；" & vbCrLf & _
        "  2. 点「一键优化」；计算中可点「中断」（停止即弃、不写回）；" & vbCrLf & _
        "  3. 结果写入「优化方案 / 提料单 / 汇总与告警」；" & vbCrLf & _
        "  4. 求解程序 " & modConfig.EXE_FILE_NAME & " 需在工作簿同目录，或加载项目录/AddIns 目录。"
    modNotify.Notify s, vbInformation, PANEL_TITLE
End Sub

Public Sub QueryCloseForm(frm As Object, ByRef Cancel As Integer, ByVal CloseMode As Integer)
    If modRunner.gPid > 0 Then
        modNotify.Notify "正在计算，请先点「中断」，待进程退出后再关闭面板。", vbExclamation, PANEL_TITLE
        Cancel = 1
    End If
End Sub

Public Sub CloseForm(frm As Object)
    If modRunner.gPid > 0 Then
        modNotify.Notify "正在计算，请先点「中断」，待进程退出后再关闭面板。", vbExclamation, PANEL_TITLE
        Exit Sub
    End If
    Unload frm
End Sub

' ---------------------------------------------------------------------------
' Ribbon 主界面入口（不依赖面板窗体）
' ---------------------------------------------------------------------------
Public Sub RibbonOptimize(Optional ByVal control As Object)
    Dim rc As Long
    Dim msg As String

    modNotify.SilentOn
    If IsTargetAddin() Then
        modNotify.Notify "请先打开一个业务工作簿，再执行优化。", vbExclamation, PANEL_TITLE
        modNotify.SilentOff
        Exit Sub
    End If
    If modRunner.gPid > 0 Then
        If modRunner.ProcessAlive(modRunner.gPid) Then
            modNotify.Notify "求解进程尚在运行，请等待完成或点「中断」。", vbExclamation, PANEL_TITLE
            modNotify.SilentOff
            Exit Sub
        End If
        modRunner.gPid = 0
    End If

    If Len(modData.StartOptimize()) = 0 Then
        modNotify.SilentOff
        modRibbon.RefreshRibbon
        Exit Sub
    End If

    rc = modRunner.WaitFinish(modConfig.RUN_TIMEOUT_SEC)
    If rc = 3 Then modRunner.StopOptimize
    msg = modData.FinishOptimize(rc)
    Application.ScreenUpdating = True
    Application.StatusBar = False
    gLastRunOk = (rc = 0 And Len(msg) = 0)
    modNotify.SilentOff

    If gLastRunOk Then
        Application.StatusBar = PANEL_TITLE & "：优化完成，结果已写入「优化方案 / 提料单 / 汇总与告警」
    Else
        modNotify.Notify msg, vbExclamation, PANEL_TITLE
    End If
    modRibbon.RefreshRibbon
End Sub

Public Sub RibbonStop(Optional ByVal control As Object)
    If modRunner.gPid > 0 Then
        modRunner.StopOptimize
        Application.StatusBar = PANEL_TITLE & "：正在中断…"
    Else
        Application.StatusBar = PANEL_TITLE & "：当前没有运行中的计算"
    End If
End Sub

Public Function HasLastRunSucceeded() As Boolean
    HasLastRunSucceeded = gLastRunOk
End Function

' ---------------------------------------------------------------------------
' 新建模板：新建并激活「型材汇总」，A-G 七列（G=可选「优化模式」）；旧表有数据则归档保留
' ---------------------------------------------------------------------------
Public Sub NewTemplate()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim nm As String
    Dim reuse As Boolean

    If IsTargetAddin() Then
        modNotify.Notify "请先打开一个业务工作簿，再新建模板。", vbExclamation, PANEL_TITLE
        Exit Sub
    End If
    If modRunner.gPid > 0 Then
        modNotify.Notify "正在计算，请先点「中断」后再新建模板。", vbExclamation, PANEL_TITLE
        Exit Sub
    End If

    Set wb = TargetWb()
    Application.ScreenUpdating = False

    Set ws = FindSheetByName(wb, modConfig.SHEET_INPUT_FALLBACK)
    If Not ws Is Nothing Then
        If TemplateHasData(ws) Then
            ' 已录入数据：移到队尾并按时间戳归档，内容原样保留、不参与优化
            If ws.Index <> wb.Sheets.Count Then ws.Move After:=wb.Sheets(wb.Sheets.Count)
            nm = UniqueSheetName(wb, modConfig.SHEET_INPUT_FALLBACK & "_备份_" & _
                                 Format$(Now, "yyyymmdd_HHmmss"))
            ws.Name = nm
            Set ws = Nothing
        ElseIf wb.Sheets.Count = 1 Then
            ' 空白旧模板且是唯一工作表：就地重置
            ws.Cells.Clear
            ws.Cells.ClearFormats
            reuse = True
        Else
            ' 空白旧模板：直接重置，不制造空归档
            Application.DisplayAlerts = False
            ws.Delete
            Application.DisplayAlerts = True
            Set ws = Nothing
        End If
    End If

    If Not reuse Then
        Set ws = wb.Sheets.Add(After:=wb.Sheets(wb.Sheets.Count))
        ws.Name = modConfig.SHEET_INPUT_FALLBACK
    End If

    BuildTemplateSheet ws
    ws.Activate
    Application.ScreenUpdating = True
    Exit Sub

fail:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    modNotify.Notify "新建模板失败：" & vbCrLf & Err.Description, vbExclamation, PANEL_TITLE
End Sub

Private Sub BuildTemplateSheet(ByVal ws As Worksheet)
    Dim hdr As Variant
    Dim c As Long

    hdr = Array(modConfig.COL_NUMBER, modConfig.COL_NAME, modConfig.COL_LENGTH, _
                modConfig.COL_QTY, modConfig.COL_ANGLE, modConfig.COL_COLOR, _
                modConfig.COL_MODE_OVERRIDE)
    For c = LBound(hdr) To UBound(hdr)
        ws.Cells(1, c + 1).value = hdr(c)
    Next c

    With ws.Range("A1:G1")
        .Font.Name = "微软雅黑"
        .Font.Size = 10
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Interior.Color = RGB(217, 217, 217)
        .Borders.LineStyle = xlContinuous
        .Borders.weight = xlThin
    End With
    ws.rows(1).RowHeight = 22

    ws.Columns("A").ColumnWidth = 14
    ws.Columns("B").ColumnWidth = 16
    ws.Columns("C").ColumnWidth = 11
    ws.Columns("D").ColumnWidth = 11
    ws.Columns("E").ColumnWidth = 11
    ws.Columns("F").ColumnWidth = 12
    ws.Columns("G").ColumnWidth = 12
    With ws.Range("A:G")
        .Font.Name = "微软雅黑"
        .Font.Size = 10
        .HorizontalAlignment = xlCenter
    End With

    On Error Resume Next
    ws.Range("A1:G1").AutoFilter
    On Error GoTo 0
End Sub

' 旧模板是否已录入数据：A1:G1 七列表头不算数据
Private Function TemplateHasData(ByVal ws As Worksheet) As Boolean
    Dim c As Range
    Dim v As String
    Dim i As Long
    Dim hdr As Variant
    Dim isHdr As Boolean

    TemplateHasData = False
    hdr = Array(modConfig.COL_NUMBER, modConfig.COL_NAME, modConfig.COL_LENGTH, _
                modConfig.COL_QTY, modConfig.COL_ANGLE, modConfig.COL_COLOR, _
                modConfig.COL_MODE_OVERRIDE)

    On Error Resume Next
    For Each c In ws.UsedRange.Cells
        v = Trim$(CStr(c.value))
        If Len(v) > 0 Then
            If c.row = 1 Then
                isHdr = False
                For i = LBound(hdr) To UBound(hdr)
                    If v = CStr(hdr(i)) Then isHdr = True
                Next i
                If Not isHdr Then
                    TemplateHasData = True
                    Exit Function
                End If
            Else
                TemplateHasData = True
                Exit Function
            End If
        End If
    Next c
    On Error GoTo 0
End Function

Private Function FindSheetByName(ByVal wb As Workbook, ByVal nm As String) As Worksheet
    Dim s As Worksheet
    For Each s In wb.Sheets
        If s.Name = nm Then
            Set FindSheetByName = s
            Exit Function
        End If
    Next s
End Function

Private Function SheetExists(ByVal wb As Workbook, ByVal nm As String) As Boolean
    Dim s As Worksheet
    On Error Resume Next
    Set s = wb.Sheets(nm)
    On Error GoTo 0
    SheetExists = Not s Is Nothing
End Function

Private Function UniqueSheetName(ByVal wb As Workbook, ByVal base As String) As String
    Dim nm As String
    Dim i As Long
    nm = base
    i = 2
    Do While SheetExists(wb, nm)
        nm = Left$(base, 28) & "_" & CStr(i)
        i = i + 1
    Loop
    UniqueSheetName = nm
End Function

' ---------------------------------------------------------------------------
' 自动化测试入口（G0 自测回路使用；不依赖面板可见）
' ---------------------------------------------------------------------------
Public Function TestRun() As Long
    Dim inputPath As String
    Dim rc As Long
    Dim msg As String

    inputPath = modData.StartOptimize()
    If Len(inputPath) = 0 Then
        TestRun = 2
        Exit Function
    End If
    Do
        rc = modRunner.WaitStep()
    Loop While rc < 0
    msg = modData.FinishOptimize(rc)
    gLastMessage = msg
    If Len(msg) > 0 Then Debug.Print "Finish: " & msg
    TestRun = rc
End Function

Public Function TestRunStop(ByVal stopAfterMs As Long) As Long
    Dim inputPath As String
    Dim rc As Long
    Dim t0 As Single
    Dim msg As String

    inputPath = modData.StartOptimize()
    If Len(inputPath) = 0 Then
        TestRunStop = 2
        Exit Function
    End If
    t0 = Timer
    Do
        rc = modRunner.WaitStep()
        If rc < 0 Then
            If (Timer - t0) * 1000 >= stopAfterMs Then modRunner.StopOptimize
        End If
    Loop While rc < 0
    msg = modData.FinishOptimize(rc)
    gLastMessage = msg
    If Len(msg) > 0 Then Debug.Print "Finish: " & msg
    TestRunStop = rc
End Function


Public Function TestLastMessage() As String
    TestLastMessage = gLastMessage
End Function


' 自动化测试入口：活动表是否已有旧模板数据（决定新建时是否归档）
Public Function TestTemplateHasData() As Boolean
    On Error Resume Next
    TestTemplateHasData = TemplateHasData(ActiveSheet)
    On Error GoTo 0
End Function


' 验证「中断」的真实 taskkill 链路：起一个 30 秒的哑进程，置 gPid 后调用
' modRunner.StopOptimize，1 秒后确认进程已被强杀。
Public Function TestStopDummy() As Boolean
    Dim svc As Object
    Dim proc As Object
    Dim pid As Long
    Dim q As Object

    On Error GoTo fail
    Set svc = GetObject("winmgmts:\\.\root\cimv2")
    Set proc = svc.Get("Win32_Process")
    proc.Create "cmd.exe /c ping -n 30 127.0.0.1 >nul", Null, Null, pid
    If pid = 0 Then
        TestStopDummy = False
        Exit Function
    End If

    modRunner.gPid = pid
    modRunner.StopOptimize

    Dim i As Long
    For i = 1 To 3
        Application.Wait Now + TimeValue("00:00:01")
        Set q = svc.ExecQuery("SELECT ProcessId FROM Win32_Process WHERE ProcessId=" & CStr(pid))
        If q.Count = 0 Then
            TestStopDummy = True
            Exit Function
        End If
    Next i
    TestStopDummy = False
    Exit Function
fail:
    TestStopDummy = False
End Function
