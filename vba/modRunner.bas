Attribute VB_Name = "modRunner"
'*****************************************************************************
' modRunner.bas  -  B 通道 Excel 壳：进程生命周期（调 exe / 进度轮询 / 停止）
'*****************************************************************************
' 设计依据：《架构设计_A内核收口_BExcel壳.md》 §2、§4.2
' 机制（对齐 Delphi 原程序，§5.1 交接文档）：
'   - Shell(cmd, vbHide) 启动内核（拿 PID）——C3 勘误（2026-12-06）：本文件
'     早期注释与旧架构文档所写「WMI Win32_Process.Create 启动」与实现不符，
'     WMI 仅用于 ProcessAlive 存活查询；T28 起同一入口改启 pythonw；
'   - 轮询循环 DoEvents + Sleep(POLL_MS) 读进度文件刷新显示，
'     等价于原程序 TApplication.ProcessMessages（@0x46E866/@0x46F8CB）；
'   - 停止按钮 = taskkill /PID /F（忠实 @0x471F34 一句置位即返回的风格），
'     进程消失且无 @DONE → 判定"已取消"，不写回（原程序停止即弃）。
' stdout 协议行（冻结，§3.2）：
'   @META {...} / @WARN 裸文本 / @PROGRESS {...} / @GROUP {...}
'   / @EARLY_STOP {...} / @RESULT {...} / @DONE {"status":"ok|stopped|error"}
'   （A2 整改 2026-12-06：@RESULT 只在 stdout 与 --out 文件，边车进度文件不再含该行）
'*****************************************************************************

Option Explicit

#If VBA7 Then
    Public Declare PtrSafe Sub apiSleep Lib "kernel32" Alias "Sleep" _
        (ByVal dwMilliseconds As Long)
#Else
    Public Declare Sub apiSleep Lib "kernel32" Alias "Sleep" _
        (ByVal dwMilliseconds As Long)
#End If

' ---------------------------------------------------------------------------
' 运行参数（由 modData 在启动前装载；保持 RunOptimize 设计签名 §4.2）
' ---------------------------------------------------------------------------

Public gMode As String            ' spec / fixed / variable
Public gKerf As Long              ' 锯缝 mm
Public gRemnant As Long           ' 余料阈值 mm
Public gStockList As String       ' fixed 模式来料长度，空格分隔，如 "6000 4800"
Public gMinLen As Long            ' variable 模式最小长
Public gMaxLen As Long            ' variable 模式最大长
Public gStepLen As Long           ' variable 模式步长
Public gSlots As Long             ' variable 模式槽位数

' ---------------------------------------------------------------------------
' 运行状态
' ---------------------------------------------------------------------------

Public gPid As Long               ' 当前子进程 PID，0 = 空闲
Public gFinished As Boolean       ' 收到 @DONE
Public gDoneStatus As String      ' @DONE 的 status 原文：ok | stopped | error
Public gDoneMessage As String     ' @DONE 附带 message（status=error 时）
Public gResultJson As String      ' 求解结果 JSON 原文（读取 --out 文件所得）
Public gProgReadPos As Long       ' 进度文件已消费到的字符偏移
Public gWarnings As Collection    ' @WARN 收集的告警（裸文本）
Public gOutJsonPath As String     ' 记录 --out 路径，@DONE ok 后读取

' 最新进度快照（@PROGRESS 解析结果，供面板进度条读取；WaitStep 单步轮询用）
Public gProgGroup As Long         ' 当前组序号（1 起）
Public gProgGroupTotal As Long    ' 总组数
Public gProgDone As Long          ' 已完成迭代单元
Public gProgTotal As Long         ' 预计算总迭代单元（对应原程序 gvar_00476C28）
Public gProgPercent As Double     ' 0-100
Public gProgValid As Boolean      ' 是否已收到过 @PROGRESS

' 内核启动前缀：core 完整 → "pythonw.exe" "entry_exe.py"；否则回退 "exe"。
' 返回空串 = 两种通道都不可用。
Private Function KernelCommand(ByVal exePath As String) As String
    Dim q As String
    q = """"
    If Len(modConfig.CoreDir()) > 0 Then
        KernelCommand = q & modConfig.LauncherPath() & q & " " & q & modConfig.ScriptPath() & q
    ElseIf Len(exePath) > 0 Then
        KernelCommand = q & exePath & q
    End If
End Function

' ---------------------------------------------------------------------------
' RunOptimize：启动求解内核（优先 core pythonw，缺失回退 GUI exe）
' 返回 True = 进程创建成功（不代表求解成功，结果看 WaitFinish）
' ---------------------------------------------------------------------------
Public Function RunOptimize(ByVal inputPath As String, _
                            ByVal outJsonPath As String, _
                            ByVal progressPath As String) As Boolean
    Dim cmd As String
    Dim exePath As String
    Dim kernel As String
    Dim q As String

    RunOptimize = False

    ' T28：优先 core（pythonw + 源码）；缺失时回退 GUI 版 exe（应急通道）。
    ' 两者都不可用才拒绝启动，避免因 py 目录缺失阻断旧版可用路径。
    exePath = modConfig.EXE_PATH()
    kernel = KernelCommand(exePath)
    If Len(kernel) = 0 Then
        modNotify.Notify "未找到可用的求解内核。" & vbCrLf & vbCrLf & _
               "请确认插件同目录存在 py\（core 文件夹）或 " & modConfig.EXE_FILE_NAME & _
               "（GUI 版），必要时重跑安装脚本。", _
               vbExclamation, modConfig.APP_TITLE
        Exit Function
    End If

    ' 清理上一轮遗留的进度/结果文件
    modConfig.KillFileIfExists outJsonPath
    modConfig.KillFileIfExists progressPath

    ' 重置运行状态
    gPid = 0
    gFinished = False
    gDoneStatus = ""
    gDoneMessage = ""
    gResultJson = ""
    gProgReadPos = 0
    gProgGroup = 0
    gProgGroupTotal = 0
    gProgDone = 0
    gProgTotal = 0
    gProgPercent = 0
    gProgValid = False
    gOutJsonPath = outJsonPath
    Set gWarnings = New Collection

    ' 组装命令行（§3.1 CLI 契约：文件进 / JSON 出 + 边车进度文件）
    ' T29：.json 输入契约自包含 config，仅传 --from-json + --out + --progress-file；
    '      .xlsx 走原 CLI（config 经 --mode/--kerf/... 传入）。
    q = """"
    If LCase$(Right$(inputPath, 5)) = ".json" Then
        cmd = kernel & " --from-json " & q & inputPath & q
    Else
        cmd = kernel & " " & q & inputPath & q
        cmd = cmd & " --mode " & gMode
        cmd = cmd & " --kerf " & CStr(gKerf)
        cmd = cmd & " --remnant " & CStr(gRemnant)
        If gMode = modConfig.MODE_FIXED Then
            If Len(Trim$(gStockList)) > 0 Then cmd = cmd & " --stock " & Trim$(gStockList)
        ElseIf gMode = modConfig.MODE_VARIABLE Then
            cmd = cmd & " --min " & CStr(gMinLen)
            cmd = cmd & " --max " & CStr(gMaxLen)
            cmd = cmd & " --step " & CStr(gStepLen)
            cmd = cmd & " --slots " & CStr(gSlots)
        End If
        ' spec 模式无附加参数（规格随输入 xlsx 的规格库 sheet 走）
    End If
    cmd = cmd & " --out """ & outJsonPath & """"
    cmd = cmd & " --progress-file """ & progressPath & """"

    ' Shell + vbHide 启动子进程（隐藏窗口，直接返回 PID；64 位安全）
    On Error GoTo startFail
    gPid = Shell(cmd, vbHide)
    On Error GoTo 0

    If gPid = 0 Then
        modNotify.Notify "启动求解程序失败。" & vbCrLf & _
               "命令行：" & vbCrLf & cmd, vbExclamation, modConfig.APP_TITLE
        Exit Function
    End If

    Application.StatusBar = APP_TITLE & "：已启动求解进程（PID " & CStr(gPid) & "）…"
    RunOptimize = True
    Exit Function

startFail:
    Dim startErr As String
    startErr = Err.Description          ' 先取描述：On Error 语句会重置 Err
    On Error GoTo 0
    gPid = 0
    modNotify.Notify "启动求解程序时出错：" & vbCrLf & startErr & vbCrLf & vbCrLf & _
           "请确认本机 Windows 环境可运行求解内核（py\ 或 " & modConfig.EXE_FILE_NAME & "）。", _
           vbExclamation, modConfig.APP_TITLE
End Function

' ---------------------------------------------------------------------------
' PollAndPump：读进度文件自上次偏移到 EOF，逐行解析协议行并刷新显示。
' 由 WaitFinish 循环调用（DoEvents + Sleep 等价 ProcessMessages）。
' ---------------------------------------------------------------------------
Public Sub PollAndPump()
    Dim text As String
    Dim tail As String
    Dim lines() As String
    Dim i As Long
    Dim ln As String
    Dim spaceAt As Long
    Dim mark As String
    Dim payload As String

    If gProgReadPos < 0 Then gProgReadPos = 0

    ' 每次全量读（进度文件很小），按字符偏移取未消费的尾部；
    ' 文件正被写入时 ADODB 可能瞬时失败，静默跳过等下一次轮询。
    text = ReadUtf8Text(modConfig.TempProgressPath())
    If Len(text) <= gProgReadPos Then Exit Sub
    tail = Mid$(text, gProgReadPos + 1)

    ' 只消费到最后一个完整换行为止（防半行协议行被提前解析）
    Dim lastLf As Long
    lastLf = InStrRev(tail, vbLf)
    If lastLf = 0 Then Exit Sub          ' 没有完整行，等下一轮
    gProgReadPos = gProgReadPos + lastLf
    tail = Left$(tail, lastLf - 1)

    If Len(tail) = 0 Then Exit Sub
    lines = Split(Replace(tail, vbCrLf, vbLf), vbLf)
    For i = LBound(lines) To UBound(lines)
        ln = Trim$(lines(i))
        If Len(ln) > 0 And Left$(ln, 1) = "@" Then
            spaceAt = InStr(ln, " ")
            If spaceAt = 0 Then
                mark = UCase$(ln)
                payload = ""
            Else
                mark = UCase$(Left$(ln, spaceAt - 1))
                payload = Mid$(ln, spaceAt + 1)
            End If
            Select Case mark
                Case "@META"
                    ' 首行元信息，暂仅记录进度起点
                    Application.StatusBar = APP_TITLE & "：开始计算…"
                Case "@PROGRESS"
                    ShowProgress payload
                Case "@WARN"
                    ' @WARN 后为裸字符串（§3.2）
                    If Not gWarnings Is Nothing Then gWarnings.Add payload
                Case "@GROUP"
                    ' 组结束标记：解析 name/status 提示（解析失败静默）
                    ShowGroupDone payload
                Case "@EARLY_STOP"
                    Application.StatusBar = APP_TITLE & "：零浪费早停，提前收工…"
                Case "@DONE"
                    gFinished = True
                    gDoneStatus = ""
                    gDoneMessage = ""
                    ParseDone payload
                Case "@RESULT"
                    ' 完整 JSON 由 --out 文件读取（本行不在此消费）
                Case Else
                    ' 未知协议行：忽略（向前兼容）
            End Select
        End If
    Next i
End Sub

' 解析 @PROGRESS {"group":2,"group_total":7,"done":12,"total":48,"percent":25.0}
Private Sub ShowProgress(ByVal payload As String)
    Dim obj As Object
    On Error Resume Next
    Set obj = JsonConverter.ParseJson(payload)
    On Error GoTo 0
    If obj Is Nothing Then Exit Sub
    ' 写进度快照（面板进度条数据源；字段缺失静默跳过）
    On Error Resume Next
    gProgGroup = CLng(obj("group"))
    gProgGroupTotal = CLng(obj("group_total"))
    gProgDone = CLng(obj("done"))
    gProgTotal = CLng(obj("total"))
    gProgPercent = CDbl(obj("percent"))
    gProgValid = True
    On Error GoTo 0
    Application.StatusBar = APP_TITLE & "：第 " & CStr(gProgGroup) & "/" & _
        CStr(gProgGroupTotal) & " 组，进度 " & CStr(Format$(gProgPercent, "0.0")) & "%"
End Sub

' 解析 @GROUP {"index":2,"name":"立柱","status":"ok"}
Private Sub ShowGroupDone(ByVal payload As String)
    Dim obj As Object
    On Error Resume Next
    Set obj = JsonConverter.ParseJson(payload)
    On Error GoTo 0
    If obj Is Nothing Then Exit Sub
    If obj("status") = "fail" Then
        Application.StatusBar = APP_TITLE & "：组「" & CStr(obj("name")) & "」求解失败"
    End If
End Sub

' 解析 @DONE {"status":"ok","message":"..."}
Private Sub ParseDone(ByVal payload As String)
    Dim obj As Object
    On Error Resume Next
    Set obj = JsonConverter.ParseJson(payload)
    On Error GoTo 0
    If Not obj Is Nothing Then
        gDoneStatus = CStr(obj("status"))
        If Not IsNull(obj("message")) Then gDoneMessage = CStr(obj("message"))
    Else
        ' 无法解析的 @DONE：保守视为 error，避免把半成品当成功写回
        gDoneStatus = "error"
        gDoneMessage = "@DONE 行无法解析: " & payload
    End If
End Sub

' 进程是否存活（WMI 查询，无 API 声明）
Public Function ProcessAlive(ByVal pid As Long) As Boolean
    Dim wmi As Object
    Dim procs As Object
    On Error GoTo fail
    Set wmi = GetObject("winmgmts:\\.\root\cimv2")
    Set procs = wmi.ExecQuery("SELECT ProcessId FROM Win32_Process WHERE ProcessId = " & CStr(pid))
    ProcessAlive = (procs.Count > 0)
    Exit Function
fail:
    On Error GoTo 0
    ProcessAlive = False
End Function

' ---------------------------------------------------------------------------
' WaitStep：单步轮询（面板窗体驱动进度条用）。
' 返回：-1 = 仍在运行（调用方刷完界面后继续调）
'       0/1/2 = 终态（同 WaitFinish：成功/已取消/错误）
' 内部含 DoEvents + Sleep(POLL_MS)，等价原程序 ProcessMessages 节奏。
' ---------------------------------------------------------------------------
Public Function WaitStep() As Long
    DoEvents
    PollAndPump

    If gFinished Then
        gPid = 0
        Select Case gDoneStatus
            Case "ok":      WaitStep = 0
            Case "stopped": WaitStep = 1
            Case Else:      WaitStep = 2
        End Select
        Exit Function
    End If

    If Not ProcessAlive(gPid) Then
        ' 进程已退出：最后再抽一次尾巴（可能刚写完 @DONE）
        DoEvents
        PollAndPump
        If gFinished Then
            Select Case gDoneStatus
                Case "ok":      WaitStep = 0
                Case "stopped": WaitStep = 1
                Case Else:      WaitStep = 2
            End Select
        Else
            ' 无 @DONE 即判定"已取消"——原程序停止即弃，不写回
            WaitStep = 1
        End If
        gPid = 0
        Exit Function
    End If

    apiSleep modConfig.POLL_MS
    WaitStep = -1
End Function

' ---------------------------------------------------------------------------
' WaitFinish：轮询直到 @DONE / 进程消失 / 超时（WaitStep 的整段封装）。
' 返回：0 = 成功（@DONE ok，结果在 gResultJson）
'       1 = 已取消（进程消失且无 @DONE，或 @DONE stopped）
'       2 = 错误（@DONE error）
'       3 = 超时（进程仍在跑）
' ---------------------------------------------------------------------------
Public Function WaitFinish(ByVal timeoutSec As Long) As Long
    Dim t0 As Single
    Dim elapsed As Single
    Dim rc As Long

    t0 = Timer
    Do
        rc = WaitStep()
        If rc >= 0 Then
            WaitFinish = rc
            Exit Function
        End If
        ' Timer 跨午夜处理
        elapsed = Timer - t0
        If elapsed < 0 Then elapsed = elapsed + 86400!
        If elapsed > CSng(timeoutSec) Then
            WaitFinish = 3
            Exit Function
        End If
    Loop
End Function

' ---------------------------------------------------------------------------
' StopOptimize：停止按钮。忠实 @0x471F34 一句置位即返回的风格——
' taskkill 强杀子进程（整棵枚举树瞬时退出，§1.1 三层收口），
' 轮询循环随后发现进程消失且无 @DONE → 提示"已取消"，不写回。
' ---------------------------------------------------------------------------
Public Sub StopOptimize()
    If gPid > 0 Then
        On Error Resume Next
        Shell "taskkill /PID " & CStr(gPid) & " /T /F", vbHide
        On Error GoTo 0
        gPid = 0
    End If
End Sub

' ---------------------------------------------------------------------------
' 读取 --out 的 JSON 结果文件（UTF-8）。@DONE ok 之后调用。
' ---------------------------------------------------------------------------
Public Function LoadResultJson() As Boolean
    gResultJson = ReadUtf8Text(gOutJsonPath)
    LoadResultJson = (Len(gResultJson) > 0)
End Function

' 恢复状态栏
Public Sub ClearStatusBar()
    Application.StatusBar = False
End Sub

' ---------------------------------------------------------------------------
' RunLayoutPass（T23 引入 / T25 改造）：优化方案表接入豆包 A4 版式引擎。
' T25 起引擎直接吃求解 JSON（--from-result + build_model，失败组也产
' 「求解失败:」块），不再复制/另存单表副本——窗口事件与临时簿各少一个。
' 流程：exe --layout --from-result → 渲染表拷回换旧表 → 清理。
' 任一步失败返回原因、原表不动（旧版式保留），优化流程不中断。
' DisplayAlerts 破例说明（T23 落档）：换表需删旧表，此处做【作用域化】
'   DisplayAlerts=False，用完立即恢复；区别于全局压制，错误处理器保证恢复。
' 返回："" = 成功；非空 = 失败原因（调用方写入汇总与告警）。
' ---------------------------------------------------------------------------
Public Function RunLayoutPass() As String
    Dim q As String
    Dim outPath As String
    Dim logPath As String
    Dim wbSrc As Workbook
    Dim wbOut As Workbook
    Dim wsOld As Worksheet
    Dim wsCopy As Worksheet
    Dim pid As Long
    Dim cmd As String
    Dim kernel As String
    Dim t0 As Single
    Dim elapsed As Single
    Dim alertsSaved As Boolean

    RunLayoutPass = ""
    On Error GoTo fail

    ' T28：版式引擎同在 core（cutter_layout.py）或 exe 内，按可用通道启动
    kernel = KernelCommand(modConfig.EXE_PATH())
    If Len(kernel) = 0 Then
        RunLayoutPass = "找不到可用的求解内核（py\ 或 GUI 版 exe），版式渲染跳过"
        Exit Function
    End If
    If Not modConfig.FileExists(gOutJsonPath) Then
        RunLayoutPass = "求解结果 JSON 不存在，无法渲染版式：" & gOutJsonPath
        Exit Function
    End If

    outPath = modConfig.TempLayoutOutPath()
    logPath = modConfig.TempLayoutLogPath()
    modConfig.KillFileIfExists outPath
    modConfig.KillFileIfExists logPath

    ' 1) 调内核 --layout --from-result（T25：引擎直读求解 JSON，失败组也产块；
    '    Shell + vbHide 隐藏窗口；--log 让引擎自写错误日志）
    q = """"
    cmd = kernel & " --layout --from-result " & _
          q & gOutJsonPath & q & _
          " --out " & q & outPath & q & " --log " & q & logPath & q
    pid = Shell(cmd, vbHide)
    If pid = 0 Then
        RunLayoutPass = "版式引擎启动失败（Shell 返回 0）"
        Exit Function
    End If

    ' 3) 等待退出（正常约 1-2 秒；超时强杀整树）
    t0 = Timer
    Do While ProcessAlive(pid)
        DoEvents
        apiSleep 100
        elapsed = Timer - t0
        If elapsed < 0 Then elapsed = elapsed + 86400!
        If elapsed > CSng(modConfig.LAYOUT_TIMEOUT_SEC) Then
            On Error Resume Next
            Shell "taskkill /PID " & CStr(pid) & " /T /F", vbHide
            On Error GoTo fail
            RunLayoutPass = "版式引擎超时（超过 " & CStr(modConfig.LAYOUT_TIMEOUT_SEC) & " 秒）"
            Exit Function
        End If
    Loop

    ' 4) 成功判定 = 渲染文件存在（引擎失败时不产出 --out，原因在 stderr 日志）
    If Not modConfig.FileExists(outPath) Then
        RunLayoutPass = ExtractLayoutError(logPath)
        Exit Function
    End If

    ' 5) 渲染表拷回：拷入（旧表之前）→ 删旧表 → 改名。
    '    顺序保证任一步失败时原表仍在（拷入失败/删表前失败=旧表完好）
    Set wbOut = Workbooks.Open(outPath, ReadOnly:=True, UpdateLinks:=0)
    On Error Resume Next
    wbOut.Windows(1).Visible = False       ' 立刻隐藏渲染簿窗口，避免新窗口闪现
    On Error GoTo fail
    Set wsOld = TargetWb().Sheets(modConfig.SHEET_PLAN)
    alertsSaved = Application.DisplayAlerts
    Application.DisplayAlerts = False       ' T23 局部破例：删旧表确认弹窗，用完立即恢复
    On Error GoTo replaceFail
    wbOut.Sheets(1).Copy Before:=wsOld
    Set wsCopy = wsOld.Previous             ' 刚拷入的渲染表（紧邻旧表之前）
    wsOld.Delete
    wsCopy.Name = modConfig.SHEET_PLAN
    On Error GoTo fail
    Application.DisplayAlerts = alertsSaved
    wbOut.Close SaveChanges:=False
    Set wbOut = Nothing

    ' 6) 列宽落点（T23 口径统一）：在用户簿内按引擎携带的 LAYOUT_COLW 重设
    ApplyRenderedColWidths wsCopy

    ' 7) 视图归位（引擎渲染簿：普通视图、缩放 70、关闭网格线已随表带来）
    TargetWb().Sheets(modConfig.SHEET_PLAN).Activate
    ActiveWindow.View = xlNormalView
    ActiveWindow.Zoom = 70
    Exit Function

replaceFail:
    Dim repErr As String
    repErr = Err.Description                ' 先取描述：On Error 语句会重置 Err
    On Error Resume Next
    Application.DisplayAlerts = alertsSaved
    If Not wbOut Is Nothing Then wbOut.Close SaveChanges:=False
    On Error GoTo 0
    RunLayoutPass = "渲染表拷回失败：" & repErr & "（原表未动，旧版式保留）"
    Exit Function

fail:
    Dim errDsc As String
    errDsc = Err.Description                ' 先取描述：On Error 语句会重置 Err
    On Error Resume Next
    Application.DisplayAlerts = True
    If Not wbOut Is Nothing Then wbOut.Close SaveChanges:=False
    If Not wbSrc Is Nothing Then wbSrc.Close SaveChanges:=False
    On Error GoTo 0
    RunLayoutPass = "版式重排出错：" & errDsc & "（原表未动，旧版式保留）"
End Function

' ---------------------------------------------------------------------------
' ApplyRenderedColWidths（T23 口径统一，2026-11-30）：从渲染表携带的
' LAYOUT_COLW 定义名称读目标列宽，在【用户簿内】直接重设 A:H 列宽。
' 同簿赋值零换算 → 显示值精确 = 引擎常量（COL_W/B:C 自适应）。
' 背景：openpyxl 的 width 写入 Excel 显示值有 ~0.92 系数偏差（MDW 语义差），
' 跨簿拷贝还会二次换算，故列宽最终落点必须由本过程收口。
' 无该名称（旧渲染簿/异常）时静默跳过——保留拷贝原状，不中断流程。
' ---------------------------------------------------------------------------
Private Sub ApplyRenderedColWidths(ByVal wsPlan As Worksheet)
    Dim ref As String
    Dim parts() As String
    Dim nm As Name
    Dim i As Long
    ' sheet 级名称的 Name 带表前缀（如「优化方案!LAYOUT_COLW」），索引访问
    ' 必须带限定名——故用遍历后缀匹配，兼容两种形式
    For Each nm In wsPlan.Names
        If Right$(nm.Name, Len("LAYOUT_COLW")) = "LAYOUT_COLW" Then
            ref = CStr(nm.RefersTo)
            Exit For
        End If
    Next nm
    If Len(ref) = 0 Then Exit Sub
    ref = Replace(Replace(ref, """", ""), "=", "")   ' 去掉 ="..." 包裹
    parts = Split(ref, ",")
    If UBound(parts) <> 7 Then Exit Sub              ' 必须恰好 8 列
    For i = 1 To 8
        wsPlan.Columns(i).ColumnWidth = CDbl(parts(i - 1))
    Next i
    On Error Resume Next
    nm.Delete                                        ' 用完即删，不留痕
    On Error GoTo 0
End Sub

' 从引擎 stderr 日志提取失败原因（最后一行非空文本，UTF-8）
Private Function ExtractLayoutError(ByVal logPath As String) As String
    Dim text As String
    Dim lines() As String
    Dim i As Long
    If Not modConfig.FileExists(logPath) Then
        ExtractLayoutError = "版式引擎未产出渲染文件（无日志）"
        Exit Function
    End If
    text = ReadUtf8Text(logPath)
    If Len(text) = 0 Then
        ExtractLayoutError = "版式引擎未产出渲染文件（日志为空）"
        Exit Function
    End If
    lines = Split(Replace(text, vbCrLf, vbLf), vbLf)
    For i = UBound(lines) To LBound(lines) Step -1
        If Len(Trim$(lines(i))) > 0 Then
            ExtractLayoutError = Left$(Trim$(lines(i)), 200)
            Exit Function
        End If
    Next i
    ExtractLayoutError = "版式引擎未产出渲染文件（日志为空）"
End Function

' ---------------------------------------------------------------------------
' ADODB.Stream 读取 UTF-8 文本（不依赖引用，晚绑定）
' 失败返回 ""（轮询期间文件正被写属正常现象）
' ---------------------------------------------------------------------------
Private Function ReadUtf8Text(ByVal path As String) As String
    Dim stm As Object
    ReadUtf8Text = ""
    If Not modConfig.FileExists(path) Then Exit Function
    On Error GoTo done
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 1                     ' adTypeBinary
    stm.Open
    stm.LoadFromFile path
    stm.Position = 0
    stm.Type = 2                     ' adTypeText
    stm.Charset = "utf-8"
    ReadUtf8Text = stm.ReadText()
    ' 去 UTF-8 BOM（JsonConverter 不接受 \uFEFF 前缀）
    If Left$(ReadUtf8Text, 1) = ChrW$(&HFEFF) Then
        ReadUtf8Text = Mid$(ReadUtf8Text, 2)
    End If
done:
    On Error Resume Next
    If Not stm Is Nothing Then stm.Close
    On Error GoTo 0
End Function
