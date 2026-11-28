Attribute VB_Name = "modRunner"
'*****************************************************************************
' modRunner.bas  -  B 通道 Excel 壳：进程生命周期（调 exe / 进度轮询 / 停止）
'*****************************************************************************
' 设计依据：《架构设计_A内核收口_BExcel壳.md》 §2、§4.2
' 机制（对齐 Delphi 原程序，§5.1 交接文档）：
'   - WMI Win32_Process.Create 启动打包 exe（拿 PID），免 API Declare，64 位安全；
'   - 轮询循环 DoEvents + Sleep(POLL_MS) 读进度文件刷新显示，
'     等价于原程序 TApplication.ProcessMessages（@0x46E866/@0x46F8CB）；
'   - 停止按钮 = taskkill /PID /F（忠实 @0x471F34 一句置位即返回的风格），
'     进程消失且无 @DONE → 判定"已取消"，不写回（原程序停止即弃）。
' stdout 协议行（冻结，§3.2）：
'   @META {...} / @WARN 裸文本 / @PROGRESS {...} / @GROUP {...}
'   / @EARLY_STOP {...} / @RESULT {...} / @DONE {"status":"ok|stopped|error"}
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

' ---------------------------------------------------------------------------
' RunOptimize：启动求解 exe
' 返回 True = 进程创建成功（不代表求解成功，结果看 WaitFinish）
' ---------------------------------------------------------------------------
Public Function RunOptimize(ByVal inputPath As String, _
                            ByVal outJsonPath As String, _
                            ByVal progressPath As String) As Boolean
    Dim cmd As String
    Dim wmi As Object
    Dim procDef As Object
    Dim ret As Long

    RunOptimize = False

    ' 前置校验：exe 必须存在
    If Not modConfig.FileExists(modConfig.EXE_PATH()) Then
        MsgBox "找不到求解程序：" & vbCrLf & modConfig.EXE_PATH() & vbCrLf & vbCrLf & _
               "请将「" & modConfig.EXE_FILE_NAME & "」放到本工作簿同目录后重试。", _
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
    cmd = """" & modConfig.EXE_PATH() & """ """ & inputPath & """"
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
    cmd = cmd & " --out """ & outJsonPath & """"
    cmd = cmd & " --progress-file """ & progressPath & """"

    ' WMI 启动子进程（第 4 参数回填 PID；免 Declare，64 位安全）
    On Error GoTo startFail
    Set wmi = GetObject("winmgmts:\\.\root\cimv2")
    Set procDef = wmi.Get("Win32_Process")
    Dim workDir As String
    workDir = TargetWb().Path
    If Len(workDir) = 0 Then workDir = ThisWorkbook.Path
    ret = procDef.Create(cmd, workDir, Null, gPid)
    On Error GoTo 0

    If ret <> 0 Or gPid = 0 Then
        MsgBox "启动求解程序失败（WMI 返回码 " & CStr(ret) & "）。" & vbCrLf & _
               "命令行：" & vbCrLf & cmd, vbExclamation, modConfig.APP_TITLE
        gPid = 0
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
    MsgBox "启动求解程序时出错：" & vbCrLf & startErr & vbCrLf & vbCrLf & _
           "请确认本机 Windows 环境可运行 " & modConfig.EXE_FILE_NAME, _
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
