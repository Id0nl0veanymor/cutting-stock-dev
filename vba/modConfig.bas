Attribute VB_Name = "modConfig"
'*****************************************************************************
' modConfig.bas  -  B 通道 Excel 壳：常量与路径配置
'*****************************************************************************
' 设计依据：《架构设计_A内核收口_BExcel壳.md》 §4.1
' 职责：路径常量（exe 与工作簿同目录）、临时文件路径、sheet 名、
'       C 契约列名常量、运行参数默认值。
' 无任何可变状态，仅常量与纯函数。
'*****************************************************************************

Option Explicit

' ---------------------------------------------------------------------------
' 程序与运行常量
' ---------------------------------------------------------------------------

' 主界面标题（状态栏/消息框使用）
Public Const APP_TITLE As String = "切割优化 V2010 二创"

' 打包后的求解 exe 文件名（T05 阶段由 PyInstaller 产出，须与工作簿同目录）
Public Const EXE_FILE_NAME As String = "切割优化V2010二创.exe"

' 锯缝默认值（mm，§3 口径：n-1 刀/根，45/90 度统一参数）
Public Const KERF_DEFAULT As Long = 5

' 余料/废料分界阈值默认值（mm，仅显示标注不影响计算）
Public Const REMNANT_DEFAULT As Long = 500

' 进度轮询间隔（ms，对应 Delphi ProcessMessages 的等价节奏）
Public Const POLL_MS As Long = 200

' 三模式下拉默认值：spec（按规格库选料）
Public Const MODE_DEFAULT As String = "spec"
Public Const MODE_FIXED As String = "fixed"
Public Const MODE_VARIABLE As String = "variable"
Public Const MODE_SPEC As String = "spec"

' 可变模式参数默认值（§8 待明确事项默认决策）
Public Const MIN_LEN_DEFAULT As Long = 4000
Public Const MAX_LEN_DEFAULT As Long = 7000
Public Const STEP_DEFAULT As Long = 500
Public Const SLOTS_DEFAULT As Long = 4

' 求解总超时（秒），超时提示用户可用停止按钮终止
Public Const RUN_TIMEOUT_SEC As Long = 3600

' 版式 pass 超时（秒，T23）：exe 冷启动约 1 秒 + openpyxl 渲染，120 秒足够宽裕
Public Const LAYOUT_TIMEOUT_SEC As Long = 120

' T29（2026-12-06）：输入契约 JSON 化开关。True=走 --from-json 临时 JSON 契约
' （省去契约簿 SaveAs，暖机更快）；False=回退原 xlsx 契约簿通道。
' 一行可切；两条通道的 result.json 逐字段等价已由 tests/test_from_json.py 覆盖。
Public Const USE_JSON_CONTRACT As Boolean = True

' B6（2026-12-06）：core 内核契约版本锚（manifest.json 的 json_version 必须与
' 此一致才视为可用；与 cutter_layout.PATCH_VERSION 同源演进）。
' 注意：VBA 模块级声明必须位于第一个过程之前，故置于本常量区。
Public Const CORE_JSON_VERSION As String = "1.1"

' ---------------------------------------------------------------------------
' 工作簿 sheet 约定名
' ---------------------------------------------------------------------------

' 输入数据 sheet：优先「型材需求」，兼容旧版「型材汇总」（§4.1 工作簿约定）
Public Const SHEET_INPUT_PRIMARY As String = "型材需求"
Public Const SHEET_INPUT_FALLBACK As String = "型材汇总"

' 可选输入 sheet（存在则复制进临时契约工作簿）
Public Const SHEET_SPEC_LIB As String = "规格库"
Public Const SHEET_WEIGHT As String = "米重表"

' 可选运行参数 sheet（标签在 A 列，值在 B 列；缺省用默认值）
Public Const SHEET_PARAMS As String = "参数"

' 输出三 sheet（每次计算全量重建覆盖）
Public Const SHEET_PLAN As String = "优化方案"
Public Const SHEET_PICKUP As String = "提料单"
Public Const SHEET_SUMMARY As String = "汇总与告警"

' ---------------------------------------------------------------------------
' C 契约输入列名（临时输入 xlsx 的表头，与 multi_profile._COL_ALIASES 对齐，
' 见《二创任务规划与交接.md》§4；这些名字全部在 A 通道别名表内）
' ---------------------------------------------------------------------------

Public Const COL_NUMBER As String = "型材编号"
Public Const COL_NAME As String = "型材名称"
Public Const COL_SPEC As String = "型材规格"
Public Const COL_LENGTH As String = "切割长度"
Public Const COL_QTY As String = "型材数量"
Public Const COL_ANGLE As String = "切割角度"
Public Const COL_COLOR As String = "型材颜色"
Public Const COL_STOCK_OVERRIDE As String = "来料规格"
Public Const COL_MODE_OVERRIDE As String = "优化模式"

' 输入列读取别名（与 multi_profile._COL_ALIASES 保持一致，仅用于在
' 用户工作簿中定位列，写出临时表时一律用上方 C 契约规范名）
Public Const ALIAS_NUMBER As String = "型材编号|编号"
Public Const ALIAS_NAME As String = "型材名称|名称"
Public Const ALIAS_SPEC As String = "型材规格|规格|截面"
Public Const ALIAS_LENGTH As String = "切割长度|长度|件长"
Public Const ALIAS_QTY As String = "型材数量|数量|根数"
Public Const ALIAS_ANGLE As String = "切割角度|角度"
Public Const ALIAS_COLOR As String = "型材颜色|颜色"
Public Const ALIAS_STOCK As String = "来料规格|来料覆盖|选料覆盖"
Public Const ALIAS_MODE As String = "优化模式|优化方式|求解模式"

' 米重表 sheet 列约定（§4.5：型材规格 | 米重 kg/m）
Public Const WEIGHT_COL_SPEC As Long = 1      ' A 列 = 型材规格
Public Const WEIGHT_COL_WEIGHT As Long = 2    ' B 列 = 米重 kg/m

' 参数 sheet 标签
Public Const PARAM_MODE As String = "模式"
Public Const PARAM_KERF As String = "锯缝"
Public Const PARAM_REMNANT As String = "余料阈值"
Public Const PARAM_STOCK As String = "来料长度"
Public Const PARAM_MIN_LEN As String = "最小长"
Public Const PARAM_MAX_LEN As String = "最大长"
Public Const PARAM_STEP As String = "步长"
Public Const PARAM_SLOTS As String = "槽位数"

' 模式下拉的中文显示标签（存储值仍为 spec/fixed/variable；spec 中文口径 = 规格选型）
Public Const MODE_LABEL_SPEC As String = "规格选型"
Public Const MODE_LABEL_FIXED As String = "固定"
Public Const MODE_LABEL_VARIABLE As String = "可变"

' ---------------------------------------------------------------------------
' 路径函数（exe 与工作簿同目录；临时文件在 %TEMP% 下）
' ---------------------------------------------------------------------------

' 打包 exe 完整路径：优先当前工作簿同目录，其次加载项目录/AddIns 目录
' T24（2026-12-04）：只返回 GUI 子系统的 exe。控制台版即使 Shell vbHide 启动
' 仍会拉起 conhost 弹黑窗，宁可不启动也不再回退到控制台版；找不到 GUI 版时
' 返回空串，由调用方负责提示并终止（不变式：返回非空 = 一定是 GUI 版）。
Public Function EXE_PATH() As String
    Dim cand(1 To 3) As String
    Dim i As Long
    On Error Resume Next
    ' 优先级：加载项目录（随 xlam 同版本发布）> 当前工作簿同目录 > AddIns 目录
    cand(1) = ThisWorkbook.Path & Application.PathSeparator & EXE_FILE_NAME
    cand(2) = TargetWb().Path & Application.PathSeparator & EXE_FILE_NAME
    cand(3) = Environ$("APPDATA") & Application.PathSeparator & "Microsoft" & _
              Application.PathSeparator & "AddIns" & Application.PathSeparator & EXE_FILE_NAME
    On Error GoTo 0
    For i = 1 To 3
        If Len(cand(i)) > 0 Then
            If FileExists(cand(i)) Then
                If IsGuiExe(cand(i)) Then
                    EXE_PATH = cand(i)
                    Exit Function
                End If
            End If
        End If
    Next i
    EXE_PATH = ""
End Function

' 判断 exe 是否为「无控制台」的 GUI 子系统程序（PE OptionalHeader.Subsystem = 2）。
' 为什么必须判断：控制台版 exe 即使由 Shell vbHide 启动，Windows 仍会为其创建
' 控制台宿主（conhost），表现就是任务中「黑色窗口一闪而过」。
' 读不到头部时按 GUI 处理，避免误伤可用性。
Private Function IsGuiExe(ByVal path As String) As Boolean
    Dim f As Integer
    Dim peOff As Long
    Dim subSys As Integer

    IsGuiExe = True
    On Error GoTo done

    f = FreeFile
    Open path For Binary As #f
    If LOF(f) < 512 Then GoTo done

    Get #f, 61, peOff                    ' e_lfanew（0x3C，4 字节小端）
    If peOff <= 0 Or peOff > LOF(f) - 100 Then GoTo done

    Get #f, peOff + 93, subSys           ' PE + 0x5C（1 基位置 = +0x5C+1）
    If subSys = 3 Then IsGuiExe = False  ' 3 = IMAGE_SUBSYSTEM_WINDOWS_CUI（控制台）

done:
    On Error Resume Next
    If f > 0 Then Close #f
    On Error GoTo 0
End Function

' ---------------------------------------------------------------------------
' T28（2026-12-05）：统一 core 内核目录（嵌入式 Python + 源码）
' 与 EXE_PATH 同优先级：加载项目录 > 当前工作簿同目录 > AddIns 目录。
' core 完整可用时优先 pythonw 通道；否则回退 EXE_PATH，功能不变。
' ---------------------------------------------------------------------------

Public Function CoreDir() As String
    Dim cand(1 To 3) As String
    Dim i As Long
    On Error Resume Next
    cand(1) = ThisWorkbook.Path & Application.PathSeparator & "py"
    cand(2) = TargetWb().Path & Application.PathSeparator & "py"
    cand(3) = Environ$("APPDATA") & Application.PathSeparator & "Microsoft" & _
              Application.PathSeparator & "AddIns" & Application.PathSeparator & "py"
    On Error GoTo 0
    For i = 1 To 3
        If Len(cand(i)) > 0 Then
            If CoreAvailable(cand(i)) Then
                CoreDir = cand(i)
                Exit Function
            End If
        End If
    Next i
    CoreDir = ""
End Function

' core 目录是否完整可用：pythonw.exe（GUI 子系统）+ core\entry_exe.py + manifest.json
' B6（2026-12-06）：manifest.json 内容校验——json_version 与 CORE_JSON_VERSION
' 不符即视为不可用（此前只查文件存在，版本门禁形同虚设）。
' CORE_JSON_VERSION 常量声明位于模块顶部常量区（VBA 模块级声明必须在首个过程之前）。
Public Function CoreAvailable(ByVal d As String) As Boolean
    Dim pyw As String
    Dim mf As String
    Dim obj As Object
    Dim jv As String
    If Len(d) = 0 Then Exit Function
    pyw = d & Application.PathSeparator & "pythonw.exe"
    If Not FileExists(pyw) Then Exit Function
    If Not FileExists(d & Application.PathSeparator & "core" & _
                      Application.PathSeparator & "entry_exe.py") Then Exit Function
    mf = d & Application.PathSeparator & "manifest.json"
    If Not FileExists(mf) Then Exit Function
    If Not IsGuiExe(pyw) Then Exit Function
    ' manifest 内容校验：解析失败或 json_version 不符 → 该候选目录不可用
    '（CoreDir 会继续尝试其它候选；全部失败走既有「未找到可用内核」提示）
    Set obj = Nothing
    On Error Resume Next
    Set obj = JsonConverter.ParseJson(ReadUtf8File(mf))
    If Not obj Is Nothing Then jv = CStr(obj("json_version"))
    On Error GoTo 0
    If obj Is Nothing Then Exit Function
    If jv <> CORE_JSON_VERSION Then Exit Function
    CoreAvailable = True
End Function

' 读取 UTF-8 文本（B6：manifest.json 为 UTF-8；与 modRunner.ReadUtf8Text 同法，
' 本地小实现避免模块间反向依赖）
Private Function ReadUtf8File(ByVal path As String) As String
    Dim stm As Object
    ReadUtf8File = ""
    On Error GoTo done
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 1                     ' adTypeBinary
    stm.Open
    stm.LoadFromFile path
    stm.Position = 0
    stm.Type = 2                     ' adTypeText
    stm.Charset = "utf-8"
    ReadUtf8File = stm.ReadText()
    If Left$(ReadUtf8File, 1) = ChrW$(&HFEFF) Then
        ReadUtf8File = Mid$(ReadUtf8File, 2)   ' 去 BOM
    End If
done:
    On Error Resume Next
    If Not stm Is Nothing Then stm.Close
    On Error GoTo 0
End Function

' 启动器（pythonw.exe）与内核脚本（core\entry_exe.py）
Public Function LauncherPath() As String
    Dim d As String
    d = CoreDir()
    If Len(d) > 0 Then LauncherPath = d & Application.PathSeparator & "pythonw.exe"
End Function

Public Function ScriptPath() As String
    Dim d As String
    d = CoreDir()
    If Len(d) > 0 Then ScriptPath = d & Application.PathSeparator & "core" & _
                                      Application.PathSeparator & "entry_exe.py"
End Function

' 临时工作目录：%TEMP%\切割优化二创\（不存在则创建）
Public Function TempDir() As String
    Dim d As String
    d = Environ$("TEMP") & Application.PathSeparator & "切割优化二创"
    On Error Resume Next          ' 已存在时 MkDir 报错，静默忽略
    MkDir d
    On Error GoTo 0
    TempDir = d & Application.PathSeparator
End Function

' 临时契约输入 xlsx 完整路径
Public Function TempInputPath() As String
    TempInputPath = TempDir() & "contract_input.xlsx"
End Function

' T29：临时契约输入 JSON 完整路径（--from-json 参数）
Public Function TempInputJsonPath() As String
    TempInputJsonPath = TempDir() & "contract_input.json"
End Function

' 求解结果 JSON 完整路径（--out 参数）
Public Function TempResultPath() As String
    TempResultPath = TempDir() & "result.json"
End Function

' 进度边车文件完整路径（--progress-file 参数）
Public Function TempProgressPath() As String
    TempProgressPath = TempDir() & "progress.txt"
End Function

' 版式 pass：引擎渲染输出（--out，引擎成功才产出；不用 --in-place，不产生 .bak）
' T25 起引擎直读求解 JSON，layout_src 单表副本不再生成（临时簿少一个）
Public Function TempLayoutOutPath() As String
    TempLayoutOutPath = TempDir() & "layout_out.xlsx"
End Function

' 版式 pass：引擎失败原因捕获（stderr 重定向文件）
Public Function TempLayoutLogPath() As String
    TempLayoutLogPath = TempDir() & "layout_log.txt"
End Function

' 文件是否存在
Public Function FileExists(ByVal path As String) As Boolean
    FileExists = (Len(path) > 0) And (Len(Dir$(path, vbNormal + vbArchive + vbReadOnly + vbSystem)) > 0)
End Function

' 删除文件（不存在时静默忽略）
Public Sub KillFileIfExists(ByVal path As String)
    On Error Resume Next
    If Len(Dir$(path)) > 0 Then Kill path
    On Error GoTo 0
End Sub

' ---------------------------------------------------------------------------
' T23 临时文件清理（收口在此，由 modData 统一调用）：
'   ClearTempDirAll     —— 每次一键优化【开始时】清空临时目录旧文件
'                          （防堆积滚雪球，上次崩溃残留也能清掉）；
'   CleanupRunTempFiles —— 【结束时】（无论成败，错误处理器兜底）删除本次
'                          生成的契约文件（contract_input / result.json /
'                          progress.txt）与版式文件（layout_out / layout_log）。
' ---------------------------------------------------------------------------

' 清空临时目录全部文件（目录不存在时 TempDir 会先建）
Public Sub ClearTempDirAll()
    Dim d As String
    Dim f As String
    d = TempDir()
    On Error Resume Next
    f = Dir$(d & "*.*")
    Do While Len(f) > 0
        Kill d & f
        f = Dir$()
    Loop
    On Error GoTo 0
End Sub

' 删除本次运行生成的全部临时文件（无论成败都调用，防残留）
Public Sub CleanupRunTempFiles()
    KillFileIfExists TempInputPath()
    KillFileIfExists TempInputJsonPath()
    KillFileIfExists TempResultPath()
    KillFileIfExists TempProgressPath()
    KillFileIfExists TempLayoutOutPath()
    KillFileIfExists TempLayoutLogPath()
End Sub
