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
Public Function EXE_PATH() As String
    Dim cand(1 To 3) As String
    Dim i As Long
    On Error Resume Next
    cand(1) = TargetWb().Path & Application.PathSeparator & EXE_FILE_NAME
    cand(2) = ThisWorkbook.Path & Application.PathSeparator & EXE_FILE_NAME
    cand(3) = Environ$("APPDATA") & Application.PathSeparator & "Microsoft" & _
              Application.PathSeparator & "AddIns" & Application.PathSeparator & EXE_FILE_NAME
    On Error GoTo 0
    For i = 1 To 3
        If Len(cand(i)) > 0 Then
            If FileExists(cand(i)) Then
                EXE_PATH = cand(i)
                Exit Function
            End If
        End If
    Next i
    EXE_PATH = cand(1)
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

' 求解结果 JSON 完整路径（--out 参数）
Public Function TempResultPath() As String
    TempResultPath = TempDir() & "result.json"
End Function

' 进度边车文件完整路径（--progress-file 参数）
Public Function TempProgressPath() As String
    TempProgressPath = TempDir() & "progress.txt"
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
