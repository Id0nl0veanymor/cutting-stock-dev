Attribute VB_Name = "modData"
'*****************************************************************************
' modData.bas  -  B 通道 Excel 壳：取数 / 临时契约输入 xlsx / JSON 写回
'*****************************************************************************
' 设计依据：《架构设计_A内核收口_BExcel壳.md》 §4.3、§4.5
' 数据流（单向）：Excel 取数 → 临时输入契约（T29 优先 JSON，回退 xlsx C 契约列名）→ 内核 → JSON → 写回三 sheet。
' 口径（§4.5 提料单，账实相符，不移植 VBA 记账缺陷）：
'   - 总重 = 来料长度/1000 × 根数 × 米重（整支来料实重，采购口径）；
'   - 米重按【型材规格】查「米重表」sheet；缺表/未登记 → 米重与总重留空 + 告警；
'   - 利用率一律用 JSON 真值（不移植 +50/-0.5 虚高记账）。
' 硬约束：输出工作簿任何位置不得出现「新增」二字（该标记只允许在输入规格库）。
'*****************************************************************************

Option Explicit

' 米重表内存字典（spec → 米重 kg/m）
Private mWeightDict As Object

' ---------------------------------------------------------------------------
' A1a（2026-12-06）：写回分段毫秒计时（性能取证，评审报告 A1「先量后改」）。
' QueryPerformanceCounter 以 Currency 接收 64 位计数（VBA 自动 /10000），
' 精度优于 VBA Timer；日志覆盖写 %TEMP%\切割优化二创\perf_writeback.txt，
' 每次运行整体重置内容，不追加不堆积（符合临时文件自动清理约定）。
' 取证工具自身失败一律静默，不得影响写回主流程。
' ---------------------------------------------------------------------------
#If VBA7 Then
    Private Declare PtrSafe Function apiQPC Lib "kernel32" _
        Alias "QueryPerformanceCounter" (lpCount As Currency) As Long
    Private Declare PtrSafe Function apiQPF Lib "kernel32" _
        Alias "QueryPerformanceFrequency" (lpFrequency As Currency) As Long
#Else
    Private Declare Function apiQPC Lib "kernel32" _
        Alias "QueryPerformanceCounter" (lpCount As Currency) As Long
    Private Declare Function apiQPF Lib "kernel32" _
        Alias "QueryPerformanceFrequency" (lpFrequency As Currency) As Long
#End If

Private Function PerfNowMs() As Double
    Dim c As Currency, f As Currency
    On Error Resume Next
    apiQPC c
    apiQPF f
    On Error GoTo 0
    If f <= 0 Then
        PerfNowMs = Timer * 1000#           ' 兜底：QPC 不可用退 VBA Timer
    Else
        PerfNowMs = (c / f) * 1000#
    End If
End Function

Private Sub PerfMark(ByVal perf As Collection, ByRef tSeg As Double, ByVal tag As String)
    Dim tm As Double
    On Error Resume Next                    ' 计时失败不拖垮写回
    tm = PerfNowMs()
    perf.Add tag & " " & Format$(tm - tSeg, "0.0") & " ms"
    tSeg = tm
    On Error GoTo 0
End Sub

Private Sub PerfWriteLog(ByVal perf As Collection, ByVal totalMs As Double)
    Dim path As String, fh As Integer, v As Variant
    On Error Resume Next                    ' 日志写失败静默
    path = modConfig.TempDir() & "perf_writeback.txt"
    fh = FreeFile
    Open path For Output As #fh
    For Each v In perf
        Print #fh, CStr(v)
    Next v
    Print #fh, "总计 " & Format$(totalMs, "0.0") & " ms"
    Close #fh
    On Error GoTo 0
End Sub

' ---------------------------------------------------------------------------
' 一键优化：取数 → 启动 exe → 轮询等待 → 写回（主入口，绑按钮）
' ---------------------------------------------------------------------------
Public Function StartOptimize() As String
    Dim inputPath As String

    On Error GoTo fail

    If modRunner.gPid > 0 Then
        If Not modRunner.ProcessAlive(modRunner.gPid) Then
            modRunner.gPid = 0
        Else
            modNotify.Notify "求解进程尚在运行（可从面板点「中断」终止），请等待完成后再启动新的计算。", _
                   vbExclamation, modConfig.APP_TITLE
            StartOptimize = ""
            Exit Function
        End If
    End If

    Dim wbRun As Workbook
    Set wbRun = TargetWb()
    PushTargetWb wbRun

    Application.ScreenUpdating = False
    modConfig.ClearTempDirAll          ' T23：开始时清空临时目录旧文件（防堆积滚雪球）
    LoadRunParams

    If modConfig.USE_JSON_CONTRACT Then
        inputPath = ExportInputJson(modConfig.TempDir())
    Else
        inputPath = ExportInput(modConfig.TempDir())
    End If
    If Len(inputPath) = 0 Then
        modConfig.CleanupRunTempFiles  ' T23：本次未开跑也清理，不留残留
        PopTargetWb
        Application.ScreenUpdating = True
        StartOptimize = ""
        Exit Function
    End If

    If Not modRunner.RunOptimize(inputPath, modConfig.TempResultPath(), modConfig.TempProgressPath()) Then
        modConfig.CleanupRunTempFiles  ' T23：启动失败即清理本次契约文件
        PopTargetWb
        Application.ScreenUpdating = True
        StartOptimize = ""
        Exit Function
    End If

    StartOptimize = inputPath
    Exit Function

fail:
    PopTargetWb
    Application.ScreenUpdating = True
    modNotify.Notify "运行出错：" & vbCrLf & Err.Description, vbExclamation, modConfig.APP_TITLE
    StartOptimize = ""
End Function

Public Function FinishOptimize(ByVal rc As Long) As String
    Dim errDesc As String
    Dim msg As String

    On Error GoTo fail

    modRunner.ClearStatusBar

    Select Case rc
        Case 0
            If Not modRunner.LoadResultJson() Then
                msg = "求解成功但未找到结果 JSON 文件：" & vbCrLf & _
                      modConfig.TempResultPath()
            Else
                errDesc = WriteBack(modRunner.gResultJson)
                If Len(errDesc) > 0 Then
                    msg = "结果写回失败：" & vbCrLf & errDesc
                End If
            End If
        Case 1
            msg = "计算已取消，本次结果不写回（对齐原程序：停止即弃）。"
            If Len(modRunner.gDoneMessage) > 0 Then
                msg = msg & vbCrLf & modRunner.gDoneMessage
            End If
        Case 2
            msg = "求解失败：" & vbCrLf & modRunner.gDoneMessage
        Case 3
            msg = "计算超时（超过 " & CStr(modConfig.RUN_TIMEOUT_SEC) & _
                  " 秒），未写回。"
        Case Else
            msg = "未知运行状态：" & CStr(rc)
    End Select

    FinishOptimize = msg
    modConfig.CleanupRunTempFiles   ' T23：结束时（无论成败）删除本次临时文件
    PopTargetWb
    Exit Function

fail:
    modConfig.CleanupRunTempFiles   ' T23：错误处理器兜底清理（设计 Q4 硬要求）
    PopTargetWb
    FinishOptimize = "收尾出错：" & vbCrLf & Err.Description
End Function

Public Sub 一键优化()
    modNotify.SilentOn
    Dim rc As Long
    Dim msg As String

    If modRunner.gPid > 0 Then
        modNotify.Notify "求解进程尚在运行，请等待完成后再启动新的计算。", _
               vbExclamation, modConfig.APP_TITLE
        Exit Sub
    End If

    If Len(StartOptimize()) = 0 Then
        modNotify.SilentOff
        Exit Sub
    End If

    rc = modRunner.WaitFinish(modConfig.RUN_TIMEOUT_SEC)
    msg = FinishOptimize(rc)
    Application.ScreenUpdating = True
    Application.StatusBar = False
    modNotify.SilentOff

    If Len(msg) = 0 Then
        modNotify.Notify "优化完成。" & vbCrLf & _
               "结果已写入：优化方案 / 提料单 / 汇总与告警", _
               vbInformation, modConfig.APP_TITLE
    Else
        modNotify.Notify msg, vbExclamation, modConfig.APP_TITLE
    End If
End Sub

' 停止按钮（绑按钮）
Public Sub 停止计算()
    modRunner.StopOptimize
    Application.StatusBar = APP_TITLE & "：正在终止求解进程…"
End Sub

' ---------------------------------------------------------------------------
' LoadRunParams：从「参数」sheet 读运行参数（标签 A 列，值 B 列，前 30 行）。
' 缺 sheet / 缺标签时用默认值；模式非法回退 spec 并提示。
' ---------------------------------------------------------------------------
Public Sub LoadRunParams()
    Dim ws As Worksheet
    Dim i As Long
    Dim label As String
    Dim v As String

    ' 默认值（modConfig）
    modRunner.gMode = modConfig.MODE_DEFAULT
    modRunner.gKerf = modConfig.KERF_DEFAULT
    modRunner.gRemnant = modConfig.REMNANT_DEFAULT
    modRunner.gStockList = ""
    modRunner.gMinLen = modConfig.MIN_LEN_DEFAULT
    modRunner.gMaxLen = modConfig.MAX_LEN_DEFAULT
    modRunner.gStepLen = modConfig.STEP_DEFAULT
    modRunner.gSlots = modConfig.SLOTS_DEFAULT

    ' 2) 全局配置兜底（工作簿缺该参数时生效）
    ApplyGlobalParams

    Dim found As Boolean
    found = False
    For i = 1 To TargetWb().Sheets.Count
        If TargetWb().Sheets(i).Name = modConfig.SHEET_PARAMS Then found = True
    Next i
    If Not found Then Exit Sub

    Set ws = TargetWb().Sheets(modConfig.SHEET_PARAMS)
    For i = 1 To 30
        label = Trim$(CStr(ws.Cells(i, 1).value))
        v = Trim$(CStr(ws.Cells(i, 2).value))
        If Len(label) = 0 Then GoTo nextParamRow
        Select Case label
            Case modConfig.PARAM_MODE
                If v = modConfig.MODE_FIXED Or v = modConfig.MODE_VARIABLE Or v = modConfig.MODE_SPEC Then
                    modRunner.gMode = v
                Else
                    modNotify.Notify "参数表「模式」值 """ & v & """ 无效（应为 spec/fixed/variable），已按 " & _
                           modRunner.gMode & " 运行。", vbExclamation, modConfig.APP_TITLE
                End If
            Case modConfig.PARAM_KERF:        If IsNumeric(v) Then modRunner.gKerf = CLng(Val(v))
            Case modConfig.PARAM_REMNANT:     If IsNumeric(v) Then modRunner.gRemnant = CLng(Val(v))
            Case modConfig.PARAM_STOCK:       modRunner.gStockList = Replace(Replace(Replace(v, ",", " "), "，", " "), "、", " ")
            Case modConfig.PARAM_MIN_LEN:     If IsNumeric(v) Then modRunner.gMinLen = CLng(Val(v))
            Case modConfig.PARAM_MAX_LEN:     If IsNumeric(v) Then modRunner.gMaxLen = CLng(Val(v))
            Case modConfig.PARAM_STEP:        If IsNumeric(v) Then modRunner.gStepLen = CLng(Val(v))
            Case modConfig.PARAM_SLOTS:       If IsNumeric(v) Then modRunner.gSlots = CLng(Val(v))
        End Select
nextParamRow:
    Next i
End Sub

' ---------------------------------------------------------------------------
' ApplyGlobalParams：把「全局配置」的参数并入运行参数（未设置/空值不覆盖）。
' 调用顺序保证优先级：内置默认 → 全局配置 → 当前工作簿。
' ---------------------------------------------------------------------------
Private Sub ApplyGlobalParams()
    Dim v As String

    v = modGlobalConfig.GetParam(modConfig.PARAM_MODE)
    If v = modConfig.MODE_FIXED Or v = modConfig.MODE_VARIABLE Or v = modConfig.MODE_SPEC Then
        modRunner.gMode = v
    End If

    v = modGlobalConfig.GetParam(modConfig.PARAM_KERF)
    If IsNumeric(v) Then modRunner.gKerf = CLng(Val(v))
    v = modGlobalConfig.GetParam(modConfig.PARAM_REMNANT)
    If IsNumeric(v) Then modRunner.gRemnant = CLng(Val(v))
    v = modGlobalConfig.GetParam(modConfig.PARAM_STOCK)
    If Len(v) > 0 Then
        modRunner.gStockList = Replace(Replace(Replace(v, ",", " "), "，", " "), "、", " ")
    End If
    v = modGlobalConfig.GetParam(modConfig.PARAM_MIN_LEN)
    If IsNumeric(v) Then modRunner.gMinLen = CLng(Val(v))
    v = modGlobalConfig.GetParam(modConfig.PARAM_MAX_LEN)
    If IsNumeric(v) Then modRunner.gMaxLen = CLng(Val(v))
    v = modGlobalConfig.GetParam(modConfig.PARAM_STEP)
    If IsNumeric(v) Then modRunner.gStepLen = CLng(Val(v))
    v = modGlobalConfig.GetParam(modConfig.PARAM_SLOTS)
    If IsNumeric(v) Then modRunner.gSlots = CLng(Val(v))
End Sub

' ---------------------------------------------------------------------------
' ExportInput：从输入 sheet 取数生成临时契约输入 xlsx。
' 临时工作簿：sheet「型材汇总」(C 契约列名) + 「规格库」副本 + 「米重表」副本。
' 返回临时文件完整路径；取数失败/校验拒绝时 MsgBox 并返回 ""。
' ---------------------------------------------------------------------------
Public Function ExportInput(ByVal tmpDir As String) As String
    Dim wbNew As Workbook
    Dim dstWs As Worksheet
    Dim outPath As String
    Dim r As Long
    Dim wbTarget As Workbook
    Dim bgApp As Object                  ' T30：常驻隐藏实例（Nothing=回退主实例）
    Dim dataRows As Collection

    ExportInput = ""
    Set wbTarget = TargetWb()

    Set dataRows = New Collection
    If Not GatherInputRows(dataRows) Then Exit Function

    ' --- 生成临时工作簿（新建而非打开源簿，避免污染用户工作簿）---
    ' T30（2026-12-05）：契约簿移入常驻隐藏 Excel 实例。主实例内
    ' Workbooks.Add 会创建并激活新顶层窗口，随后隐藏会触发一次前台交接
    ' （Windows 按下层 Z 序交接，常落到资源管理器）——这正是 T26b 后残留的
    ' 1 次焦点退让。隐藏实例不产生桌面可见窗口，主实例零窗口事件。
    outPath = tmpDir & "contract_input.xlsx"
    modConfig.KillFileIfExists outPath

    Set bgApp = modBgApp.BgApp()
    On Error GoTo buildFail
    If bgApp Is Nothing Then
        ' 回退：隐藏实例创建失败时保持原主实例路径（可能有焦点退让，但功能不中断）
        Set wbNew = Workbooks.Add(1)
        wbNew.Windows(1).Visible = False
    Else
        Set wbNew = bgApp.Workbooks.Add(1)
    End If
    Set dstWs = wbNew.Sheets(1)
    dstWs.Name = "型材汇总"               ' 与 multi_profile.read_input 的首选 sheet 名一致

    ' 表头 + 数据组装为 2D 数组一次落笔：隐藏实例是跨进程 COM，
    ' 逐格写会把往返放大 N 倍；批量写与旧路径逐格结果等价。
    Dim outArr() As Variant
    Dim nRows As Long
    Dim arr As Variant
    Dim c As Long
    nRows = dataRows.Count
    ReDim outArr(1 To nRows + 1, 1 To 9)

    ' 表头：C 契约规范列名（§4 交接文档，全部命中 multi_profile 别名表）
    outArr(1, 1) = modConfig.COL_NUMBER
    outArr(1, 2) = modConfig.COL_NAME
    outArr(1, 3) = modConfig.COL_SPEC
    outArr(1, 4) = modConfig.COL_LENGTH
    outArr(1, 5) = modConfig.COL_QTY
    outArr(1, 6) = modConfig.COL_ANGLE
    outArr(1, 7) = modConfig.COL_COLOR
    outArr(1, 8) = modConfig.COL_STOCK_OVERRIDE
    outArr(1, 9) = modConfig.COL_MODE_OVERRIDE

    For r = 1 To nRows
        arr = dataRows(r)
        For c = 1 To 9
            outArr(r + 1, c) = arr(c - 1)    ' Array() 为 0 起始数组，第 c 列取 arr(c-1)
        Next c
    Next r

    ' 文本列先置格式再批量写值（T23 教训：.Value 会把 "5"/"83%" 强转数值）
    dstWs.Range("H:I").NumberFormat = "@"
    dstWs.Range("A1").Resize(nRows + 1, 9).value = outArr

    ' 「规格库」副本：工作簿有数据就用手簿，缺表或空表取全局配置（spec 模式选型数据源）
    If modGlobalConfig.WorkbookSheetHasData(modConfig.SHEET_SPEC_LIB) Then
        CopySheetIfExists wbTarget, modConfig.SHEET_SPEC_LIB, wbNew
    Else
        modGlobalConfig.CopyGlobalSheetTo modConfig.SHEET_SPEC_LIB, wbNew
    End If
    ' 「米重表」副本：同上（exe 不消费，B 侧写回提料单用）
    If modGlobalConfig.WorkbookSheetHasData(modConfig.SHEET_WEIGHT) Then
        CopySheetIfExists wbTarget, modConfig.SHEET_WEIGHT, wbNew
    Else
        modGlobalConfig.CopyGlobalSheetTo modConfig.SHEET_WEIGHT, wbNew
    End If

    Application.DisplayAlerts = False
    wbNew.SaveAs outPath, xlOpenXMLWorkbook
    wbNew.Close SaveChanges:=False
    Application.DisplayAlerts = True
    On Error GoTo 0

    ExportInput = outPath
    Exit Function

buildFail:
    Dim buildErr As String
    buildErr = Err.Description          ' 先取描述：On Error 语句会重置 Err
    On Error Resume Next
    Application.DisplayAlerts = True
    If Not wbNew Is Nothing Then wbNew.Close SaveChanges:=False
    On Error GoTo 0
    modNotify.Notify "生成临时输入文件失败：" & vbCrLf & buildErr, _
           vbExclamation, modConfig.APP_TITLE
End Function



' T29（2026-12-06）：抽取 ExportInput 的「取数 + 逐行校验」为可复用入口，供 xlsx 与
' JSON 两条契约通道共用，避免校验逻辑漂移、保证两通道输入等价。入参 dataRows 须
' 已 New；返回 False 表示校验失败（已弹窗提示），调用方应中止。
Private Function GatherInputRows(ByRef dataRows As Collection) As Boolean
    Dim srcWs As Worksheet
    Dim headerRow As Long
    Dim colNumber As Long, colName As Long, colSpec As Long, colLength As Long
    Dim colQty As Long, colAngle As Long, colColor As Long, colStock As Long
    Dim colMode As Long
    Dim lastRow As Long
    Dim r As Long
    Dim rec(1 To 9) As Variant    ' number,name,spec,length,qty,angle,color,stock,mode

    GatherInputRows = False

    ' --- 定位输入 sheet：活动表为标准输入表时优先，否则「型材需求」优先 ---
    Set srcWs = ResolveInputSheet()
    If srcWs Is Nothing Then
        modNotify.Notify "找不到输入数据表「" & modConfig.SHEET_INPUT_PRIMARY & _
               "」（或兼容名「" & modConfig.SHEET_INPUT_FALLBACK & "」）。", _
               vbExclamation, modConfig.APP_TITLE
        Exit Function
    End If

    ' --- 定位表头行（前 10 行内按别名找 编号+长度+数量）---
    If Not FindHeader(srcWs, headerRow, colNumber, colName, colSpec, colLength, _
                      colQty, colAngle, colColor, colStock, colMode) Then
        modNotify.Notify "在「" & srcWs.Name & "」中未找到表头（需要 编号/长度/数量 列）。", _
               vbExclamation, modConfig.APP_TITLE
        Exit Function
    End If

    ' --- 读数据行并校验 ---
    lastRow = srcWs.Cells(srcWs.rows.Count, colNumber).End(xlUp).row
    If lastRow <= headerRow Then
        modNotify.Notify "「" & srcWs.Name & "」中没有数据行。", vbExclamation, modConfig.APP_TITLE
        Exit Function
    End If

    For r = headerRow + 1 To lastRow
        rec(1) = Trim$(CStr(srcWs.Cells(r, colNumber).value))
        rec(2) = CellText(srcWs, r, colName)
        ' 六列模板无「型材规格」列：型材编号兼作规格库匹配键（用户 2026-11-13 确认）
        If colSpec > 0 Then
            rec(3) = CellText(srcWs, r, colSpec)
        Else
            rec(3) = rec(1)
        End If
        rec(4) = srcWs.Cells(r, colLength).value
        rec(5) = srcWs.Cells(r, colQty).value
        rec(6) = CellText(srcWs, r, colAngle)
        rec(7) = CellText(srcWs, r, colColor)
        rec(8) = CellText(srcWs, r, colStock)
        ' 行级「优化模式」：留空=跟随全局；可填 规格选型/固定/可变
        rec(9) = CellText(srcWs, r, colMode)

        ' 整行全空跳过
        If Len(rec(1)) > 0 Or Len(rec(2)) > 0 Or Len(rec(3)) > 0 Or _
           Len(rec(6)) > 0 Or Len(rec(7)) > 0 Or Len(rec(8)) > 0 Or _
           IsNumeric(rec(4)) Or IsNumeric(rec(5)) Then
            If Len(rec(1)) = 0 Then
                modNotify.Notify "第 " & CStr(r) & " 行「型材编号」为空，请修正后重试。", _
                       vbExclamation, modConfig.APP_TITLE
                Exit Function
            End If
            If Not IsNumeric(rec(4)) Or Val(rec(4)) <= 0 Then
                modNotify.Notify "第 " & CStr(r) & " 行切割长度 """ & CStr(rec(4)) & """ 无效（须为正数）。", _
                       vbExclamation, modConfig.APP_TITLE
                Exit Function
            End If
            If Not IsNumeric(rec(5)) Or Val(rec(5)) <= 0 Or Val(rec(5)) <> Int(Val(rec(5))) Then
                modNotify.Notify "第 " & CStr(r) & " 行型材数量 """ & CStr(rec(5)) & """ 无效（须为正整数）。", _
                       vbExclamation, modConfig.APP_TITLE
                Exit Function
            End If
            If Len(rec(9)) > 0 And NormalizeModeValue(CStr(rec(9))) = "" Then
                modNotify.Notify "第 " & CStr(r) & " 行「优化模式」值 """ & CStr(rec(9)) & _
                       """ 无效（可填：规格选型 / 固定 / 可变，留空 = 跟随全局）。", _
                       vbExclamation, modConfig.APP_TITLE
                Exit Function
            End If
            dataRows.Add Array(rec(1), rec(2), rec(3), CLng(Val(rec(4))), CLng(Val(rec(5))), _
                               rec(6), rec(7), rec(8), NormalizeModeValue(CStr(rec(9))))
        End If
    Next r
    If dataRows.Count = 0 Then
        modNotify.Notify "「" & srcWs.Name & "」中没有有效数据行。", vbExclamation, modConfig.APP_TITLE
        Exit Function
    End If
    GatherInputRows = True
End Function

' T29：读规格库有效数据行（与 ExportInput 复制的源一致：当前工作簿有数据则用之，
' 否则取全局配置）。每行返回 Array(规格, 来料长度, 状态, 备注)，供 JSON 契约的
' spec_library 使用；内核 build_library_from_entries 按此四元组解析。
' 列定位按表头名匹配（与内核 _iter_lib_rows 一致），防列序重排导致两通道不等价。
Private Function ReadSpecLibEntries() As Collection
    Dim res As Collection
    Dim ws As Worksheet
    Dim r As Long
    Dim lastRow As Long
    Dim cSpec As Long, cLen As Long, cStatus As Long, cRemark As Long
    Dim hRow As Long
    Dim cc As Long
    Dim rows As Collection
    Dim a As Variant

    Set res = New Collection
    Set ReadSpecLibEntries = res

    ' 源选择与 ExportInput 完全一致
    If modGlobalConfig.WorkbookSheetHasData(modConfig.SHEET_SPEC_LIB) Then
        On Error Resume Next
        Set ws = TargetWb().Worksheets(modConfig.SHEET_SPEC_LIB)
        On Error GoTo 0
    Else
        Set rows = modGlobalConfig.ReadRows(modConfig.SHEET_SPEC_LIB, 4)
        For r = 1 To rows.Count
            a = rows(r)
            res.Add Array(Trim$(CStr(a(0))), Trim$(CStr(a(1))), _
                          Trim$(CStr(a(2))), Trim$(CStr(a(3))))
        Next r
        Exit Function
    End If
    If ws Is Nothing Then Exit Function

    ' 按表头名定位列（前 20 行内找首个含 型材规格 + 来料长度 的行）
    cSpec = 0: cLen = 0: cStatus = 0: cRemark = 0: hRow = 0
    For r = 1 To 20
        For cc = 1 To 10
            Select Case Trim$(CStr(ws.Cells(r, cc).value))
                Case "型材规格": cSpec = cc
                Case "来料长度": cLen = cc
                Case "状态": cStatus = cc
                Case "备注": cRemark = cc
            End Select
        Next cc
        If cSpec > 0 And cLen > 0 Then hRow = r: Exit For
        cSpec = 0: cLen = 0: cStatus = 0: cRemark = 0
    Next r
    If hRow = 0 Then
        cSpec = 1: cLen = 2: cStatus = 3: cRemark = 4: hRow = 1
    End If
    If cStatus = 0 Then cStatus = cLen + 1
    If cRemark = 0 Then
        If cStatus > cLen Then cRemark = cStatus + 1 Else cRemark = cLen + 1
    End If
    lastRow = ws.Cells(ws.rows.Count, cSpec).End(xlUp).row
    For r = hRow + 1 To lastRow
        res.Add Array(Trim$(CStr(ws.Cells(r, cSpec).value)), _
                      Trim$(CStr(ws.Cells(r, cLen).value)), _
                      Trim$(CStr(ws.Cells(r, cStatus).value)), _
                      Trim$(CStr(ws.Cells(r, cRemark).value)))
    Next r
End Function

' T29：生成临时输入契约 JSON（input v1.0，自包含 config+rows+spec_library）。
' 与 ExportInput 共用 GatherInputRows 取数校验，保证两通道输入等价；
' 内核以 --from-json 读之，省去 openpyxl 加载与契约簿 SaveAs（暖机提速）。
Public Function ExportInputJson(ByVal tmpDir As String) As String
    Dim dataRows As Collection
    Dim outPath As String
    Dim root As Object
    Dim cfg As Object
    Dim jRows As Object
    Dim jLib As Object
    Dim stocks As Collection
    Dim emptyBars As Collection
    Dim i As Long
    Dim arr As Variant
    Dim row As Object
    Dim libEntries As Collection
    Dim e As Variant
    Dim libRow As Object
    Dim jsonText As String
    Dim parts() As String

    ExportInputJson = ""
    Set dataRows = New Collection
    If Not GatherInputRows(dataRows) Then Exit Function

    outPath = tmpDir & "contract_input.json"
    modConfig.KillFileIfExists outPath

    Set root = CreateObject("Scripting.Dictionary")
    root("version") = "1.0"

    ' --- config：镜像 modRunner.RunOptimize 的 CLI 拼装语义（逐字段等价）---
    Set cfg = CreateObject("Scripting.Dictionary")
    cfg("mode") = modRunner.gMode
    cfg("kerf") = modRunner.gKerf
    cfg("remnant_threshold") = modRunner.gRemnant

    ' stock_lengths：仅 fixed 模式且非空时经 CLI 传 --stock；其余为空（内核归一为 None）
    Set stocks = New Collection
    If modRunner.gMode = modConfig.MODE_FIXED Then
        If Len(Trim$(modRunner.gStockList)) > 0 Then
            parts = Split(Trim$(modRunner.gStockList))
            For i = 0 To UBound(parts)
                If Len(Trim$(parts(i))) > 0 Then stocks.Add CLng(Val(parts(i)))
            Next i
        End If
    End If
    Set cfg("stock_lengths") = stocks

    ' max_bars：CLI 从不传 --maxbars → 空（内核归一为 None）
    Set emptyBars = New Collection
    Set cfg("max_bars") = emptyBars

    ' min/max/step/slots：仅 variable 模式经 CLI 传入；其余模式内核用默认值
    ' （= modConfig 常量，与 multi_profile argparse 默认 4000/7000/500/4 一致）
    If modRunner.gMode = modConfig.MODE_VARIABLE Then
        cfg("min_len") = modRunner.gMinLen
        cfg("max_len") = modRunner.gMaxLen
        cfg("step") = modRunner.gStepLen
        cfg("slots") = modRunner.gSlots
    Else
        cfg("min_len") = modConfig.MIN_LEN_DEFAULT
        cfg("max_len") = modConfig.MAX_LEN_DEFAULT
        cfg("step") = modConfig.STEP_DEFAULT
        cfg("slots") = modConfig.SLOTS_DEFAULT
    End If
    Set root("config") = cfg

    ' --- rows：dataRows 每项为 Array(number,name,spec,length,qty,angle,color,stock,mode) ---
    Set jRows = New Collection
    For i = 1 To dataRows.Count
        arr = dataRows(i)
        Set row = CreateObject("Scripting.Dictionary")
        row("number") = CStr(arr(0))
        row("name") = CStr(arr(1))
        row("spec") = CStr(arr(2))
        row("length") = CLng(arr(3))
        row("qty") = CLng(arr(4))
        row("angle") = CStr(arr(5))
        row("color") = CStr(arr(6))
        row("stock_override") = CStr(arr(7))
        row("mode_override") = CStr(arr(8))
        jRows.Add row
    Next i
    Set root("rows") = jRows

    ' --- spec_library ---
    Set libEntries = ReadSpecLibEntries()
    Set jLib = New Collection
    For i = 1 To libEntries.Count
        e = libEntries(i)
        Set libRow = CreateObject("Scripting.Dictionary")
        libRow("spec") = CStr(e(0))
        libRow("length") = CStr(e(1))
        libRow("status") = CStr(e(2))
        libRow("remark") = CStr(e(3))
        jLib.Add libRow
    Next i
    Set root("spec_library") = jLib

    On Error GoTo writeFail
    jsonText = JsonConverter.ConvertToJson(root)
    WriteUtf8TextNoBom outPath, jsonText
    ExportInputJson = outPath
    Exit Function

writeFail:
    Dim wErr As String
    wErr = Err.Description
    modConfig.KillFileIfExists outPath
    modNotify.Notify "生成临时输入 JSON 失败：" & vbCrLf & wErr, _
           vbExclamation, modConfig.APP_TITLE
End Function

' T29：以 UTF-8 无 BOM 写文本文件（内核 json.load 按 utf-8 解析，不接受 BOM 前缀）。
Private Sub WriteUtf8TextNoBom(ByVal path As String, ByVal text As String)
    Dim stm As Object
    Dim stm2 As Object
    Dim b As Variant

    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2            ' adTypeText
    stm.Charset = "utf-8"
    stm.Open
    stm.WriteText text
    stm.Position = 0
    stm.Type = 1            ' adTypeBinary
    stm.Position = 3        ' 跳过 UTF-8 BOM（EF BB BF）
    b = stm.Read
    stm.Close

    Set stm2 = CreateObject("ADODB.Stream")
    stm2.Type = 1
    stm2.Open
    stm2.Write b
    stm2.SaveToFile path, 2   ' adSaveCreateOverWrite
    stm2.Close
End Sub


' 按 sheet 名取工作表（不存在返回 Nothing）
Private Function GetSheetByName(ByVal nm As String) As Worksheet
    Dim i As Long
    For i = 1 To TargetWb().Sheets.Count
        If TargetWb().Sheets(i).Name = nm Then
            Set GetSheetByName = TargetWb().Sheets(i)
            Exit Function
        End If
    Next i
End Function

' 输入表优先级：活动表属于目标工作簿且名为标准输入表时优先；
' 否则维持「型材需求」优先，再回退「型材汇总」。
Private Function ResolveInputSheet() As Worksheet
    Dim act As Worksheet
    Dim nm As String

    On Error Resume Next
    Set act = ActiveSheet
    On Error GoTo 0
    If Not act Is Nothing Then
        If StrComp(act.Parent.FullName, TargetWb().FullName, vbTextCompare) = 0 Then
            nm = act.Name
            If nm = modConfig.SHEET_INPUT_PRIMARY Or nm = modConfig.SHEET_INPUT_FALLBACK Then
                Set ResolveInputSheet = act
                Exit Function
            End If
        End If
    End If

    Set ResolveInputSheet = GetSheetByName(modConfig.SHEET_INPUT_PRIMARY)
    If ResolveInputSheet Is Nothing Then
        Set ResolveInputSheet = GetSheetByName(modConfig.SHEET_INPUT_FALLBACK)
    End If
End Function

' 自动化测试入口：返回当前将被读取的输入表名
Public Function TestInputSheetName() As String
    Dim ws As Worksheet
    Set ws = ResolveInputSheet()
    If ws Is Nothing Then
        TestInputSheetName = ""
    Else
        TestInputSheetName = ws.Name
    End If
End Function

' 可选列读取：列号 0（表头不存在）时返回空串
Private Function CellText(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As String
    CellText = ""
    If c > 0 Then CellText = Trim$(CStr(ws.Cells(r, c).value))
End Function

' 行级「优化模式」值归一化：空 → ""（跟随全局）；
' 规格选型/spec → spec，固定/固定来料/fixed → fixed，可变/可变步长/步长/variable → variable
Public Function NormalizeModeValue(ByVal v As String) As String
    Dim s As String
    s = LCase$(Replace(Replace(Trim$(v), " ", ""), ChrW$(&H3000), ""))
    Select Case s
        Case "spec", "规格选型"
            NormalizeModeValue = modConfig.MODE_SPEC
        Case "fixed", "固定", "固定来料"
            NormalizeModeValue = modConfig.MODE_FIXED
        Case "variable", "可变", "可变步长", "步长"
            NormalizeModeValue = modConfig.MODE_VARIABLE
        Case Else
            NormalizeModeValue = ""
    End Select
End Function

' ---------------------------------------------------------------------------
' 归并（Ribbon「归并数据」）：粘贴数据后清理输入表 ——
'   1) 删除整行皆空的空行；
'   2) 按 编号+切割长度+切割角度(数值归一)+型材颜色 归并重复行，「型材数量」累加；
'      角度做数值归一并统一分隔符（90.0-90.0 / 90-90 / 90/90 视为相同），
'      并剥离 180.0_ 等杂散前缀、去掉 .0 尾巴，回写清洗后的角度（135-45）；
'      四列不同则不合并；同组名称/优化模式/来料规格/来料规格覆盖取首条非空值；
'   3) 就地改写，改写前自动把原表复制到 sheet 队尾备份（*_归并前_时间戳）。
' 无法归并的行（缺编号/长度 或 数量非数值）原样保留、不参与合并。
' 返回结果说明；silent=True 不弹窗（自动化测试用）。
' ---------------------------------------------------------------------------
Public Function MergeInputRows(Optional ByVal silent As Boolean = False) As String
    Dim ws As Worksheet
    Dim headerRow As Long
    Dim colNumber As Long, colName As Long, colSpec As Long, colLength As Long
    Dim colQty As Long, colAngle As Long, colColor As Long, colStock As Long
    Dim colMode As Long
    Dim lastRow As Long, lastCol As Long
    Dim r As Long, c As Long, i As Long
    Dim dict As Object            ' 归并键 → 记录序号
    Dim recDict As Object         ' 记录序号 → 行值数组
    Dim vals As Variant
    Dim rec As Variant
    Dim key As String
    Dim v As Variant
    Dim qtyVal As Double
    Dim numT As String, lenT As String, qtyT As String
    Dim angleNorm As String
    Dim nEmpty As Long, nMerged As Long, nKept As Long
    Dim newLast As Long
    Dim backupName As String
    Dim okBackup As Boolean

    If IsTargetAddin() Then
        MergeInputRows = "请先打开一个业务工作簿，再执行归并。"
        If Not silent Then modNotify.Notify MergeInputRows, vbExclamation, modConfig.APP_TITLE
        Exit Function
    End If

    Set ws = ResolveInputSheet()
    If ws Is Nothing Then
        MergeInputRows = "找不到输入数据表「" & modConfig.SHEET_INPUT_PRIMARY & _
                         "」（或兼容名「" & modConfig.SHEET_INPUT_FALLBACK & "」）。"
        If Not silent Then modNotify.Notify MergeInputRows, vbExclamation, modConfig.APP_TITLE
        Exit Function
    End If

    If Not FindHeader(ws, headerRow, colNumber, colName, colSpec, colLength, _
                      colQty, colAngle, colColor, colStock, colMode) Then
        MergeInputRows = "在「" & ws.Name & "」中未找到表头（需要 编号/长度/数量 列）。"
        If Not silent Then modNotify.Notify MergeInputRows, vbExclamation, modConfig.APP_TITLE
        Exit Function
    End If

    lastRow = ws.UsedRange.row + ws.UsedRange.rows.Count - 1
    lastCol = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).column
    If lastCol < colQty Then lastCol = colQty
    If lastRow <= headerRow Then
        MergeInputRows = "「" & ws.Name & "」没有可归并的数据行。"
        If Not silent Then modNotify.Notify MergeInputRows, vbExclamation, modConfig.APP_TITLE
        Exit Function
    End If

    ' --- 扫描：收集空行 / 归并键 ---
    Set dict = CreateObject("Scripting.Dictionary")
    Set recDict = CreateObject("Scripting.Dictionary")
    nEmpty = 0: nMerged = 0: nKept = 0

    For r = headerRow + 1 To lastRow
        numT = CleanCellText(ws.Cells(r, colNumber).value)
        lenT = CleanCellText(ws.Cells(r, colLength).value)
        qtyT = CleanCellText(ws.Cells(r, colQty).value)
        If Len(numT) = 0 And Len(lenT) = 0 And Len(qtyT) = 0 Then
            nEmpty = nEmpty + 1                       ' 空行：丢弃
        Else
            ReDim vals(1 To lastCol)
            For c = 1 To lastCol
                vals(c) = ws.Cells(r, c).value
            Next c
            v = ws.Cells(r, colQty).value
            angleNorm = NormAngleText(CellText(ws, r, colAngle))
            If colAngle > 0 Then vals(colAngle) = angleNorm   ' 回写清洗后的角度（剥前缀/去 .0）
            If Len(numT) > 0 And Len(lenT) > 0 And IsNumeric(v) Then
                qtyVal = CDbl(v)
                vals(colQty) = qtyVal
                key = numT & "|" & lenT & "|" & angleNorm & "|" & _
                      CleanCellText(CellText(ws, r, colColor))
                If dict.Exists(key) Then
                    rec = recDict(CStr(dict(key)))
                    rec(colQty) = CDbl(rec(colQty)) + qtyVal    ' 数量累加
                    ' 覆盖列取首条非空值
                    If colMode > 0 Then
                        If Len(CleanCellText(rec(colMode))) = 0 And _
                           Len(CleanCellText(vals(colMode))) > 0 Then rec(colMode) = vals(colMode)
                    End If
                    If colSpec > 0 Then
                        If Len(CleanCellText(rec(colSpec))) = 0 And _
                           Len(CleanCellText(vals(colSpec))) > 0 Then rec(colSpec) = vals(colSpec)
                    End If
                    If colStock > 0 Then
                        If Len(CleanCellText(rec(colStock))) = 0 And _
                           Len(CleanCellText(vals(colStock))) > 0 Then rec(colStock) = vals(colStock)
                    End If
                    recDict(CStr(dict(key))) = rec
                    nMerged = nMerged + 1
                Else
                    nKept = nKept + 1
                    dict.Add key, nKept
                    recDict.Add CStr(nKept), vals
                End If
            Else
                ' 缺编号/长度或数量非数值：原样保留，不参与合并
                nKept = nKept + 1
                recDict.Add CStr(nKept), vals
            End If
        End If
    Next r

    ' --- 备份（就地改写前）---
    Application.ScreenUpdating = False
    On Error GoTo fail
    okBackup = BackupSheetForMerge(ws, backupName)

    ' --- 就地改写：先写归并后的行，再删除多余行 ---
    newLast = headerRow + 1
    For i = 1 To nKept
        rec = recDict(CStr(i))
        For c = 1 To lastCol
            ws.Cells(newLast, c).value = rec(c)
        Next c
        newLast = newLast + 1
    Next i
    If lastRow >= newLast Then ws.rows(newLast & ":" & lastRow).Delete
    ws.Activate
    Application.ScreenUpdating = True
    On Error GoTo 0

    MergeInputRows = "归并完成：数据行 " & (nKept + nMerged + nEmpty) & _
                     " → 保留 " & nKept & " 行（合并重复 " & nMerged & _
                     " 行，清除空行 " & nEmpty & " 行）。"
    If okBackup Then
        MergeInputRows = MergeInputRows & vbCrLf & "原表已备份为「" & backupName & "」。"
    Else
        MergeInputRows = MergeInputRows & vbCrLf & "（备份失败，已直接改写）"
    End If
    If Not silent Then modNotify.Notify MergeInputRows, vbInformation, modConfig.APP_TITLE
    Exit Function

fail:
    Dim errDsc As String
    errDsc = Err.Description            ' 先取描述：On Error 语句会重置 Err
    On Error Resume Next
    Application.ScreenUpdating = True
    On Error GoTo 0
    MergeInputRows = "归并失败：" & errDsc
    If Not silent Then modNotify.Notify MergeInputRows, vbExclamation, modConfig.APP_TITLE
End Function

' 文本清洗：去半角/全角空格并 trim（用于归并键比较）
Private Function CleanCellText(ByVal v As Variant) As String
    Dim s As String
    On Error Resume Next
    s = CStr(v)
    On Error GoTo 0
    s = Replace(s, " ", "")
    s = Replace(s, ChrW$(&H3000), "")   ' 全角空格
    CleanCellText = Trim$(s)
End Function

' 角度归一：分隔符统一为 -（含全角减号与 /）；
' 每段剥离杂散前缀（取最后一个 _ 之后的内容，如 180.0_135.0 → 135.0）；
' 数值段去小数尾零（90.0-90.0 → 90-90，135.0 → 135）。
Private Function NormAngleText(ByVal s As String) As String
    Dim t As String
    Dim parts() As String
    Dim i As Long
    Dim p As String
    Dim k As Long
    t = Replace(Trim$(s), " ", "")
    t = Replace(t, ChrW$(&H3000), "")
    t = Replace(t, ChrW$(&HFF0D), "-")  ' 全角减号
    t = Replace(t, "/", "-")
    If Len(t) = 0 Then Exit Function
    parts = Split(t, "-")
    For i = LBound(parts) To UBound(parts)
        p = Trim$(parts(i))
        k = InStrRev(p, "_")
        If k > 0 Then p = Mid$(p, k + 1)    ' 剥离 180.0_ / 90_ 等杂散前缀
        p = Trim$(p)
        If Len(p) > 0 And IsNumeric(p) Then p = CStr(CDbl(p))
        If i > LBound(parts) Then NormAngleText = NormAngleText & "-"
        NormAngleText = NormAngleText & p
    Next i
End Function

' 就地改写前把原表复制到队尾备份，返回备份表名（失败返回 False）
Private Function BackupSheetForMerge(ByVal ws As Worksheet, ByRef backupName As String) As Boolean
    Dim wb As Workbook
    Dim nm As String
    Dim i As Long

    backupName = ""
    On Error GoTo fail
    Set wb = ws.Parent
    ws.Copy After:=wb.Sheets(wb.Sheets.Count)
    nm = ws.Name & "_归并前_" & Format$(Now, "yyyymmdd_HHmmss")
    If Len(nm) > 31 Then nm = Left$(nm, 31)
    i = 2
    Do While SheetNameExistsWb(wb, nm)
        nm = Left$(ws.Name & "_归并前_" & Format$(Now, "yyyymmdd_HHmmss"), 28) & "_" & CStr(i)
        i = i + 1
    Loop
    wb.Sheets(wb.Sheets.Count).Name = nm
    backupName = nm
    BackupSheetForMerge = True
    Exit Function
fail:
    On Error Resume Next
    BackupSheetForMerge = False
End Function

Private Function SheetNameExistsWb(ByVal wb As Workbook, ByVal nm As String) As Boolean
    Dim s As Worksheet
    SheetNameExistsWb = False
    For Each s In wb.Worksheets
        If s.Name = nm Then
            SheetNameExistsWb = True
            Exit Function
        End If
    Next s
End Function

' 在前 10 行中定位表头（含全角空格清洗）；按别名匹配列号。
' 最少要有 编号 + 长度 + 数量 三列（与 multi_profile._map_header 同口径）。
Private Function FindHeader(ws As Worksheet, ByRef headerRow As Long, _
                            ByRef colNumber As Long, ByRef colName As Long, _
                            ByRef colSpec As Long, ByRef colLength As Long, _
                            ByRef colQty As Long, ByRef colAngle As Long, _
                            ByRef colColor As Long, ByRef colStock As Long, _
                            ByRef colMode As Long) As Boolean
    Dim r As Long, c As Long
    Dim h As String
    For r = 1 To 10
        colNumber = 0: colName = 0: colSpec = 0: colLength = 0
        colQty = 0: colAngle = 0: colColor = 0: colStock = 0: colMode = 0
        For c = 1 To ws.UsedRange.Columns.Count + 4
            h = CleanHeader(CStr(ws.Cells(r, c).value))
            Select Case True
                Case h = "":                      ' 空单元格
                Case MatchAlias(h, modConfig.ALIAS_NUMBER):  colNumber = c
                Case MatchAlias(h, modConfig.ALIAS_NAME):    colName = c
                Case MatchAlias(h, modConfig.ALIAS_SPEC):    colSpec = c
                Case MatchAlias(h, modConfig.ALIAS_LENGTH):  colLength = c
                Case MatchAlias(h, modConfig.ALIAS_QTY):     colQty = c
                Case MatchAlias(h, modConfig.ALIAS_ANGLE):   colAngle = c
                Case MatchAlias(h, modConfig.ALIAS_COLOR):   colColor = c
                Case MatchAlias(h, modConfig.ALIAS_STOCK):   colStock = c
                Case MatchAlias(h, modConfig.ALIAS_MODE):    colMode = c
            End Select
        Next c
        If colNumber > 0 And colLength > 0 And colQty > 0 Then
            headerRow = r
            FindHeader = True
            Exit Function
        End If
    Next r
End Function

' 表头清洗：去空格（含全角）与不可见字符
Private Function CleanHeader(ByVal s As String) As String
    s = Replace(s, " ", "")
    s = Replace(s, ChrW$(&H3000), "")   ' 全角空格
    CleanHeader = Trim$(s)
End Function

' h 是否命中别名串（竖线分隔）
Private Function MatchAlias(ByVal h As String, ByVal aliases As String) As Boolean
    Dim parts() As String
    Dim i As Long
    parts = Split(aliases, "|")
    For i = LBound(parts) To UBound(parts)
        If h = parts(i) Then
            MatchAlias = True
            Exit Function
        End If
    Next i
End Function

' 把源工作簿的 sheet 值复制到新工作簿；无该 sheet 返回 False（用于回退全局配置）
Private Function CopySheetIfExists(ByVal wbSrc As Workbook, ByVal nm As String, ByVal wbDst As Workbook) As Boolean
    Dim ws As Worksheet
    Dim i As Long
    Dim used As Range
    Dim dst As Worksheet

    CopySheetIfExists = False
    For i = 1 To wbSrc.Sheets.Count
        If wbSrc.Sheets(i).Name = nm Then
            Set ws = wbSrc.Sheets(i)
            Set dst = wbDst.Sheets.Add(After:=wbDst.Sheets(wbDst.Sheets.Count))
            dst.Name = nm
            Set used = ws.UsedRange
            dst.Range("A1").Resize(used.rows.Count, used.Columns.Count).value = used.value
            CopySheetIfExists = True
            Exit Function
        End If
    Next i
End Function

' ---------------------------------------------------------------------------
' WriteBack：ParseJson → 三 sheet 全量重建（每次覆盖，不加任何标记列）。
' 排版：modLayout 旧版式先行（兜底），随后 T23 版式 pass 交引擎重排优化方案。
' 返回 "" 或错误描述。
' ---------------------------------------------------------------------------

' 告警去重：JSON 侧与运行期 @WARN 会重复同一条，输出前统一按 trim 后文本去重。
Private Sub AddAlertUnique(ByVal alerts As Collection, ByVal seen As Object, ByVal msg As String)
    Dim k As String
    k = Trim$(msg)
    If Len(k) = 0 Then Exit Sub
    If Not seen.Exists(k) Then
        seen.Add k, True
        alerts.Add k
    End If
End Sub

Public Function WriteBack(ByVal jsonText As String) As String
    Dim root As Object
    Dim groups As Object
    Dim summary As Object
    Dim updatingSaved As Boolean
    Dim interactiveSaved As Boolean
    Dim eventsSaved As Boolean
    Dim perf As Collection
    Dim t0 As Double, tSeg As Double

    On Error GoTo fail

    ' 统一管控 ScreenUpdating：覆盖整个写回周期，
    ' 防止 modLayout / RunLayoutPass 内部操作刷新屏幕导致闪屏
    updatingSaved = Application.ScreenUpdating
    interactiveSaved = Application.Interactive
    eventsSaved = Application.EnableEvents
    Application.ScreenUpdating = False
    ' Interactive=False：写回期间 Excel 不响应输入、不激活/重绘新建窗口。
    ' 这是消除「另存临时簿 / 打开渲染簿」时新窗口闪屏的关键——
    ' ScreenUpdating 只挡单元格重绘，挡不住新窗口的创建与激活。
    Application.Interactive = False
    Application.EnableEvents = False

    ' A1a 分段计时起点（取证日志见 PerfWriteLog）
    Set perf = New Collection
    t0 = PerfNowMs()
    tSeg = t0

    ' 1) 解析 JSON（JsonConverter，第三方原样引入）
    Set root = JsonConverter.ParseJson(jsonText)
    PerfMark perf, tSeg, "1-JSON解析"

    ' 2) 载入米重表字典（按型材规格）
    LoadWeightDict
    PerfMark perf, tSeg, "2-米重字典"

    ' 3) 收集告警：JSON warnings + 运行期 @WARN + 米重缺失告警
    Dim alerts As Collection
    Set alerts = New Collection
    Dim seen As Object
    Set seen = CreateObject("Scripting.Dictionary")
    Dim jw As Variant
    If Not IsNull(root("warnings")) Then
        For Each jw In root("warnings")
            AddAlertUnique alerts, seen, CStr(jw)
        Next jw
    End If
    If Not modRunner.gWarnings Is Nothing Then
        Dim w As Variant
        For Each w In modRunner.gWarnings
            AddAlertUnique alerts, seen, CStr(w)
        Next w
    End If

    ' 4) 重建三个输出 sheet（顺序：优化方案 / 提料单 / 汇总与告警）
    Application.DisplayAlerts = False
    RebuildSheet modConfig.SHEET_PLAN
    RebuildSheet modConfig.SHEET_PICKUP
    RebuildSheet modConfig.SHEET_SUMMARY
    Application.DisplayAlerts = True
    PerfMark perf, tSeg, "3-三表重建"

    ' --- 优化方案：groups[] ---
    ' T26（2026-12-04）：payload.layout（v1.1）存在且版本匹配时，优化方案整表
    ' （值 + 版式）由 modApply.ApplySheetPatch 一次落笔——不再写数据/套旧版式/
    ' 二次调 exe（--layout pass），全程零新窗口（窗口事件 2→0、exe 调用 2→1）。
    ' 补丁缺失 / 版本不符 / 落笔失败 → 回退旧路径（WritePlanGroups +
    ' LayoutPlanSheet + RunLayoutPass，保留至 T27 收口），原因写入汇总与告警，
    ' 优化流程不中断。
    Dim wsPlan As Worksheet
    Set wsPlan = TargetWb().Sheets(modConfig.SHEET_PLAN)
    Set groups = root("groups")

    Dim usePatch As Boolean
    Dim patch As Object
    usePatch = False
    Set patch = Nothing
    If JsonStr(root("version")) = modApply.PATCH_VERSION Then
        If IsObject(root("layout")) Then
            Set patch = root("layout")
            usePatch = True
        End If
    End If

    Dim layoutErr As String
    layoutErr = ""
    If usePatch Then
        layoutErr = modApply.ApplySheetPatch(wsPlan, patch)
        If Len(layoutErr) > 0 Then
            usePatch = False
            AddAlertUnique alerts, seen, "版式补丁应用失败，已退回旧版式：" & layoutErr
        End If
    End If
    If Not usePatch Then
        WritePlanGroups wsPlan, groups
    End If
    PerfMark perf, tSeg, "4-优化方案写入" & IIf(usePatch, "(版式补丁)", "(旧版式)")

    ' --- 提料单：summary.stock_summary + 米重表查询（§4.5 口径）---
    Dim wsPickup As Worksheet
    Set wsPickup = TargetWb().Sheets(modConfig.SHEET_PICKUP)
    Set summary = root("summary")
    WritePickupRows wsPickup, summary("stock_summary"), alerts
    PerfMark perf, tSeg, "5-提料单写入"

    ' 5) 排版（modLayout 旧版式：优化方案版式同时充当版式引擎失败的回退兜底；
    '    补丁路径的优化方案版式已由补丁完成，跳过）
    If Not usePatch Then
        modLayout.LayoutPlanSheet wsPlan
    End If
    modLayout.LayoutPickupSheet wsPickup
    PerfMark perf, tSeg, "6-提料单排版"

    ' 6) 版式 pass（T23/T25，回退路径专用）：引擎重排「优化方案」（版式规范
    '    唯一真相源在 exe 侧）。T25 起引擎直接吃求解 JSON（--from-result），
    '    失败组也由引擎渲染「求解失败:」块，不再整表跳过；失败 = 保留旧版式 +
    '    原因写入汇总与告警，优化流程不中断。T26 主路径不进入本分支。
    If Not usePatch Then
        layoutErr = modRunner.RunLayoutPass()
        If Len(layoutErr) > 0 Then
            AddAlertUnique alerts, seen, "版式重排失败：" & layoutErr
        End If
    End If
    PerfMark perf, tSeg, IIf(usePatch, "7-版式pass(主路径跳过)", "7-版式pass(回退路径)")

    ' --- 汇总与告警（放最后写，便于纳入版式 pass 结果）---
    Dim wsSummary As Worksheet
    Set wsSummary = TargetWb().Sheets(modConfig.SHEET_SUMMARY)
    WriteSummaryRows wsSummary, root, alerts
    modLayout.LayoutSummarySheet wsSummary
    PerfMark perf, tSeg, "8-汇总写入排版"

    ' T26c（2026-12-04）：收尾停回「优化方案」展示页——提料单/汇总的建表
    ' 与排版会把活动表切走，优化完成后用户应直接看到方案页。
    TargetWb().Sheets(modConfig.SHEET_PLAN).Activate

    PerfWriteLog perf, PerfNowMs() - t0     ' A1a：分段耗时取证日志
    WriteBack = ""
    Application.EnableEvents = eventsSaved
    Application.Interactive = interactiveSaved
    Application.ScreenUpdating = updatingSaved
    Exit Function

fail:
    Dim errDsc As String
    errDsc = Err.Description            ' 先取描述：On Error 语句会重置 Err
    On Error Resume Next
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.Interactive = True
    Application.ScreenUpdating = updatingSaved
    On Error GoTo 0
    WriteBack = "JSON 解析或写回出错：" & errDsc & _
                "（若为损坏 JSON，请检查求解程序输出）"
End Function

' 删除同名 sheet（存在时）并新建空白 sheet
Private Sub RebuildSheet(ByVal nm As String)
    Dim i As Long
    For i = TargetWb().Sheets.Count To 1 Step -1
        If TargetWb().Sheets(i).Name = nm Then
            TargetWb().Sheets(i).Delete
        End If
    Next i
    TargetWb().Sheets.Add After:=TargetWb().Sheets(TargetWb().Sheets.Count)
    TargetWb().Sheets(TargetWb().Sheets.Count).Name = nm
End Sub

' 米重表 → 字典（spec → kg/m）。缺表时字典为空（后续逐条告警）。
Private Sub LoadWeightDict()
    Dim ws As Worksheet
    Dim r As Long
    Dim spec As String
    Dim w As Variant

    Set mWeightDict = CreateObject("Scripting.Dictionary")
    ' 工作簿米重表为空/缺失时回退全局配置
    If Not modGlobalConfig.WorkbookSheetHasData(modConfig.SHEET_WEIGHT) Then
        modGlobalConfig.FillWeightDict mWeightDict
        Exit Sub
    End If
    Set ws = GetSheetByName(modConfig.SHEET_WEIGHT)
    If ws Is Nothing Then Exit Sub

    For r = 2 To ws.Cells(ws.rows.Count, modConfig.WEIGHT_COL_SPEC).End(xlUp).row
        spec = NormSpecKey(ws.Cells(r, modConfig.WEIGHT_COL_SPEC).value)
        w = ws.Cells(r, modConfig.WEIGHT_COL_WEIGHT).value
        If Len(spec) > 0 And IsNumeric(w) Then
            mWeightDict(spec) = CDbl(w)
        End If
    Next r
End Sub

' 规格键归一（T19，2026-11-29 用户确认）：匹配时大小写不敏感（120x120 = 120X120），
' 全角空格转半角、压缩连续空格；仅用于查找比较，用户表中的登记原文不改动。
Public Function NormSpecKey(ByVal v As Variant) As String
    Dim s As String
    On Error Resume Next
    s = CStr(v)
    On Error GoTo 0
    s = Replace(s, ChrW$(&H3000), " ")   ' 全角空格
    s = Trim$(s)
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    NormSpecKey = LCase$(s)
End Function

' JSON null（VBA-JSON 返回字符串 "Null"）转空串
Private Function JsonStr(ByVal v As Variant) As String
    If IsNull(v) Then
        JsonStr = ""
    ElseIf IsEmpty(v) Then
        JsonStr = ""
    Else
        JsonStr = CStr(v)
        If JsonStr = "Null" Then JsonStr = ""
    End If
End Function

' ---------------------------------------------------------------------------
' 优化方案数据装载（版式由 modLayout.LayoutPlanSheet 施加）
' 每组块：型材名称/颜色/锯缝 → 需求明细 → 表头 → 方案行 → 合计行 → 组间分界行
' ---------------------------------------------------------------------------
Private Sub WritePlanGroups(ByVal ws As Worksheet, ByVal groups As Object)
    Dim r As Long
    Dim g As Object
    Dim b As Object
    Dim i As Long
    Dim utilVal As Double

    ' A1:H1 标题（组数据从第 2 行开始：顶部项目行与空行已按用户 2026-11-28 要求移除）
    ws.Cells(1, 1).value = "优化下料表"

    r = 2
    For Each g In groups
        If JsonStr(g("error")) <> "" Then
            ' 失败组块：头部 + 失败原因（与 write_excel 的失败块同构；编号列已移除）
            ws.Cells(r, 1).value = "型材名称:"
            ws.Cells(r, 2).value = JsonStr(g("name"))
            ws.Cells(r, 5).value = "颜色:"
            ws.Cells(r, 6).value = JsonStr(g("color"))
            r = r + 1
            ws.Cells(r, 1).value = "求解失败:"
            ws.Cells(r, 2).value = JsonStr(g("error"))
            r = r + 2
        Else
            ' 组头（编号信息已移除，B:D 由排版合并显示名称）
            ws.Cells(r, 1).value = "型材名称:"
            ws.Cells(r, 2).value = JsonStr(g("name"))
            ws.Cells(r, 5).value = "颜色:"
            ws.Cells(r, 6).value = JsonStr(g("color"))
            ws.Cells(r, 7).value = "锯缝:"
            ws.Cells(r, 8).value = modRunner.gKerf
            r = r + 1
            ' 需求明细（demand 长度→件数，长度降序）
            ws.Cells(r, 1).value = "需求明细:"
            ws.Cells(r, 2).value = DemandText(g("demand"))
            r = r + 1
            ' 方案表头
            ws.Cells(r, 1).value = "序号"
            ws.Cells(r, 2).value = "下料方案"
            ws.Cells(r, 5).value = "长度"
            ws.Cells(r, 6).value = "数量"
            ws.Cells(r, 7).value = "余料"
            ws.Cells(r, 8).value = "利用率"
            r = r + 1
            ' 方案行（B:D 合并交排版处理；利用率=真值，无 +50 虚高）
            i = 0
            For Each b In g("bars")
                i = i + 1
                ws.Cells(r, 1).value = CStr(i) & "#"
                ws.Cells(r, 2).value = JsonStr(b("text"))
                ws.Cells(r, 5).value = CDbl(b("bar_len"))
                ws.Cells(r, 6).value = CLng(b("times"))
                If JsonStr(b("waste_tag")) = "" Then
                    If CLng(b("waste")) = 0 Then
                        ws.Cells(r, 7).value = ""      ' T23 口径（2026-11-30）：余料 0 留空不回填
                    Else
                        ws.Cells(r, 7).value = CLng(b("waste"))
                    End If
                Else
                    ws.Cells(r, 7).value = CLng(b("waste")) & "（" & JsonStr(b("waste_tag")) & "）"
                End If
                If CDbl(b("bar_len")) > 0 Then
                    utilVal = (CDbl(b("bar_len")) - CDbl(b("waste"))) / CDbl(b("bar_len"))
                Else
                    utilVal = 0
                End If
                ' T23：利用率写文本百分比（如 83.67%）——版式引擎按 data_only 读值，
                ' 数值+NumberFormat 会被引擎渲染成裸小数（0.83666...），格式丢失；
                ' 先置文本格式 "@"，否则 "83.67%" 会被 Excel 自动解析回数值
                ws.Cells(r, 8).NumberFormat = "@"
                ws.Cells(r, 8).value = Format$(utilVal, "0%")
                r = r + 1
            Next b
            ' 合计行（2026-11-30 用户定稿）：移除「总原料」；
            ' 支数合计:A:E 合并由引擎渲染处理，数据 F=支数 / G=组利用率: / H=值
            ws.Cells(r, 1).value = "支数合计:"
            ws.Cells(r, 6).value = CLng(g("total_bars"))
            ws.Cells(r, 7).value = "组利用率:"
            ws.Cells(r, 8).NumberFormat = "@"   ' 防 "94%" 被解析回数值
            ws.Cells(r, 8).value = Format$(CDbl(g("utilization")), "0%")
            r = r + 2
        End If
    Next g
End Sub

' demand（字符串键→件数）转 "[5800X2]    [920X1]"（]与[间 4 空格，用户 2026-11-28），长度降序
Private Function DemandText(ByVal demand As Object) As String
    Dim keys() As Variant
    Dim i As Long, j As Long
    Dim t As Variant
    Dim s As String

    If demand Is Nothing Then Exit Function
    keys = demand.keys
    ' 冒泡降序（键为字符串形式的整数长度）
    For i = LBound(keys) To UBound(keys) - 1
        For j = i + 1 To UBound(keys)
            If CDbl(keys(j)) > CDbl(keys(i)) Then
                t = keys(i): keys(i) = keys(j): keys(j) = t
            End If
        Next j
    Next i
    For i = LBound(keys) To UBound(keys)
        s = s & IIf(Len(s) > 0, "    ", "") & "[" & keys(i) & "X" & CStr(demand(keys(i))) & "]"
    Next i
    DemandText = s
End Function

' ---------------------------------------------------------------------------
' 提料单数据装载（§4.5 口径，XCTL 记账缺陷不移植）：
'   按 (型材规格, 来料长度) 聚合，一行 = stock_summary 一项；
'   总重 = 来料长度/1000 × 根数 × 米重（按型材规格查「米重表」）。
' ---------------------------------------------------------------------------
Private Sub WritePickupRows(ByVal ws As Worksheet, ByVal stockSummary As Object, ByVal alerts As Collection)
    Dim r As Long
    Dim i As Long
    Dim s As Object
    Dim spec As String
    Dim barLen As Double
    Dim barsCnt As Double
    Dim weight As Variant
    Dim totalWeight As Double
    Dim sumBars As Double
    Dim sumWeight As Double
    Dim hasWeight As Boolean

    ' 抬头（A1:K1 合并交排版）
    ws.Cells(1, 1).value = "型材备料单"

    ' 表头行（§4.5 列：序号｜型材规格｜来料长度｜根数｜单位｜米重｜总重；项目信息行已移除）
    ws.Cells(2, 1).value = "序号"
    ws.Cells(2, 2).value = "型材规格"
    ws.Cells(2, 3).value = "来料长度"
    ws.Cells(2, 4).value = "根数"
    ws.Cells(2, 5).value = "单位"
    ws.Cells(2, 6).value = "米重"
    ws.Cells(2, 7).value = "总重"

    r = 3
    i = 0
    sumBars = 0
    sumWeight = 0
    hasWeight = False
    For Each s In stockSummary
        i = i + 1
        spec = JsonStr(s("spec"))
        barLen = CDbl(s("bar_len"))
        barsCnt = CDbl(s("bars"))
        ws.Cells(r, 1).value = i
        ws.Cells(r, 2).value = spec
        ws.Cells(r, 3).value = barLen
        ws.Cells(r, 4).value = barsCnt
        ws.Cells(r, 5).value = "支"

        If mWeightDict.Exists(NormSpecKey(spec)) Then
            weight = mWeightDict(NormSpecKey(spec))
            ws.Cells(r, 6).value = weight
            ' 本实现口径：整支来料实重 = 来料长度/1000 × 根数 × 米重
            ' （不移植 VBA 原式 件长/1000×采购支数×米重 的记账缺陷）
            totalWeight = barLen / 1000# * barsCnt * CDbl(weight)
            ws.Cells(r, 7).value = totalWeight
            sumWeight = sumWeight + totalWeight
            hasWeight = True
        Else
            ' 缺米重：留空 + 告警（§4.5）
            ws.Cells(r, 6).value = ""
            ws.Cells(r, 7).value = ""
            alerts.Add "型材规格 " & spec & " 缺米重，总重未计"
        End If
        sumBars = sumBars + barsCnt
        r = r + 1
    Next s

    ' 合计行：SUM 根数与总重
    If i > 0 Then
        ws.Cells(r, 1).value = "合计"
        ws.Cells(r, 4).value = sumBars
        If hasWeight Then
            ws.Cells(r, 7).value = sumWeight
            ws.Cells(r, 7).NumberFormat = "0.00"
        Else
            ws.Cells(r, 7).value = ""
        End If
        r = r + 1
    End If

    ' 签名栏目行（照 XCTL「型材提料签名栏目」移植：设计/校对/审核/仓库/采购/领料）
    r = r + 1
    ws.Cells(r, 1).value = "设计:"
    ws.Cells(r, 3).value = "校对:"
    ws.Cells(r, 4).value = "审核:"
    ws.Cells(r, 6).value = "仓库:"
    ws.Cells(r, 8).value = "采购:"
    ws.Cells(r, 10).value = "领料:"
End Sub

' ---------------------------------------------------------------------------
' 汇总与告警数据装载：
'   ① 各组利用率表 ② 失败组及原因 ③ 告警列表 ④ 总利用率
' ---------------------------------------------------------------------------
Private Sub WriteSummaryRows(ByVal ws As Worksheet, ByVal root As Object, ByVal alerts As Collection)
    Dim r As Long
    Dim g As Object
    Dim f As Object
    Dim summary As Object
    Dim i As Long

    Set summary = root("summary")

    ws.Cells(1, 1).value = "汇总与告警"
    r = 3

    ' ① 各组利用率表（组名/编号/颜色/支数/总原料/组利用率）
    ws.Cells(r, 1).value = "一、各组利用率（利用率 = 需求总长 ÷ 原料总长）"
    r = r + 1
    ws.Cells(r, 1).value = "组名"
    ws.Cells(r, 2).value = "编号"
    ws.Cells(r, 3).value = "颜色"
    ws.Cells(r, 4).value = "支数"
    ws.Cells(r, 5).value = "总原料"
    ws.Cells(r, 6).value = "组利用率"
    r = r + 1
    For Each g In root("groups")
        ws.Cells(r, 1).value = JsonStr(g("name"))
        ws.Cells(r, 2).value = JsonStr(g("number"))
        ws.Cells(r, 3).value = JsonStr(g("color"))
        If JsonStr(g("error")) <> "" Then
            ws.Cells(r, 4).value = "-"
            ws.Cells(r, 5).value = "-"
            ws.Cells(r, 6).value = "-"
        Else
            ws.Cells(r, 4).value = CLng(g("total_bars"))
            ws.Cells(r, 5).value = CLng(g("material_total"))
            ws.Cells(r, 6).value = CDbl(g("utilization"))
            ws.Cells(r, 6).NumberFormat = "0.00%"
        End If
        r = r + 1
    Next g

    ' ② 失败组及原因（JSON failed_groups，含分模式提示）
    r = r + 1
    ws.Cells(r, 1).value = "二、失败组及原因"
    r = r + 1
    ws.Cells(r, 1).value = "序号"
    ws.Cells(r, 2).value = "组名"
    ws.Cells(r, 3).value = "原因"
    r = r + 1
    If Not IsNull(summary("failed_groups")) Then
        For Each f In summary("failed_groups")
            ws.Cells(r, 1).value = CLng(f("index"))
            ws.Cells(r, 2).value = JsonStr(f("name"))
            ws.Cells(r, 3).value = JsonStr(f("reason"))
            r = r + 1
        Next f
    End If
    If CLng(summary("failed")) = 0 Then
        ws.Cells(r, 3).value = "（无失败组）"
        r = r + 1
    End If

    ' ③ 告警列表（warnings 原文，含断货剔除告警；米重缺失告警已并入）
    r = r + 1
    ws.Cells(r, 1).value = "三、告警"
    r = r + 1
    i = 0
    Dim a As Variant
    For Each a In alerts
        i = i + 1
        ws.Cells(r, 1).value = i
        ws.Cells(r, 2).value = CStr(a)
        r = r + 1
    Next a
    If i = 0 Then
        ws.Cells(r, 2).value = "（无告警）"
        r = r + 1
    End If

    ' ④ 总利用率（仅计成功组，§3 口径）
    r = r + 1
    ws.Cells(r, 1).value = "四、总利用率（仅计成功组）"
    ws.Cells(r, 3).value = CDbl(summary("utilization"))
    ws.Cells(r, 3).NumberFormat = "0.00%"
End Sub
