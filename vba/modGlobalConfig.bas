Attribute VB_Name = "modGlobalConfig"
'*****************************************************************************
' modGlobalConfig.bas - 全局配置（参数 / 规格库 / 米重表）的创建、双写同步与读取
'*****************************************************************************
' 主文件：%APPDATA%\切割优化V2010\全局配置.xlsx
' 镜像  ：<加载项目录>\全局配置.xlsx
' 规则：
'   1) 两份都不存在 → 建主文件（不可写则建镜像），再复制到另一份；
'   2) 只存在一份     → 复制到缺失的一份；
'   3) 两份都存在     → 以修改时间较新的一份为准覆盖另一份（只读/被占用则跳过）；
'   4) 读取用（只读）打开 + 按修改时间缓存，文件变化自动失效重读；
'   5) 取值优先级：当前工作簿 → 全局配置 → 内置默认。
' 本模块只在用户显式「应用到当前工作簿」时写工作簿，优化过程不改用户数据。
'*****************************************************************************

Option Explicit

Public Const GLOBAL_FILE_NAME As String = "全局配置.xlsx"
Private Const CONFIG_FOLDER As String = "切割优化V2010"

Public gLastApplyInfo As String          ' 最近一次应用到工作簿的内容说明

Private mPathPrimary As String           ' 测试/自定义覆盖
Private mPathMirror As String

Private mCachePath As String
Private mCacheStamp As Double
Private mCacheParams As Object           ' 参数标签 → 值
Private mCacheSheets As Object           ' sheet 名 → True

' ---------------------------------------------------------------------------
' 路径
' ---------------------------------------------------------------------------
Public Function PrimaryPath() As String
    If Len(mPathPrimary) > 0 Then
        PrimaryPath = mPathPrimary
    Else
        PrimaryPath = Environ$("APPDATA") & Application.PathSeparator & CONFIG_FOLDER & _
                      Application.PathSeparator & GLOBAL_FILE_NAME
    End If
End Function

Public Function MirrorPath() As String
    Dim d As String
    If Len(mPathMirror) > 0 Then
        MirrorPath = mPathMirror
        Exit Function
    End If
    d = ThisWorkbook.path
    If Len(d) = 0 Then
        MirrorPath = ""
    Else
        MirrorPath = d & Application.PathSeparator & GLOBAL_FILE_NAME
    End If
End Function

' 当前实际生效的一份（主文件优先，缺失时用镜像）
Public Function ActivePath() As String
    If modConfig.FileExists(PrimaryPath()) Then
        ActivePath = PrimaryPath()
    ElseIf modConfig.FileExists(MirrorPath()) Then
        ActivePath = MirrorPath()
    Else
        ActivePath = ""
    End If
End Function

Public Function ConfigExists() As Boolean
    ConfigExists = (Len(ActivePath()) > 0)
End Function

' 自动化测试：改写路径后重新检查
Public Sub SetPathsForTest(ByVal primary As String, ByVal mirror As String)
    mPathPrimary = primary
    mPathMirror = mirror
    InvalidateCache
End Sub

Public Sub InvalidateCache()
    mCacheStamp = -1
    mCachePath = ""
    Set mCacheParams = Nothing
    Set mCacheSheets = Nothing
End Sub

' ---------------------------------------------------------------------------
' 创建与双写同步
' ---------------------------------------------------------------------------
Public Sub EnsureExists()
    Dim p As String
    Dim m As String
    Dim pt As Double
    Dim mt As Double

    On Error Resume Next
    p = PrimaryPath()
    m = MirrorPath()
    If Len(p) = 0 And Len(m) = 0 Then Exit Sub

    If Not modConfig.FileExists(p) And Not modConfig.FileExists(m) Then
        CreateConfigFile p, m
        Exit Sub
    End If

    If modConfig.FileExists(p) And modConfig.FileExists(m) Then
        pt = FileDateTime(p)
        mt = FileDateTime(m)
        If pt >= mt Then
            CopyFileTo p, m
        Else
            CopyFileTo m, p
        End If
    ElseIf modConfig.FileExists(p) Then
        CopyFileTo p, m
    Else
        CopyFileTo m, p
    End If
End Sub

Private Function CreateConfigFile(ByVal p As String, ByVal m As String) As Boolean
    Dim target As String
    Dim wb As Workbook
    Dim prev As Workbook
    Dim ws As Worksheet

    On Error Resume Next
    CreateConfigFile = False
    target = ""
    If Len(p) > 0 Then
        If EnsureParentDir(p) Then target = p
    End If
    If Len(target) = 0 And Len(m) > 0 Then
        If EnsureParentDir(m) Then target = m
    End If
    If Len(target) = 0 Then Exit Function
    On Error GoTo fail

    Set prev = ActiveWorkbook
    Application.ScreenUpdating = False
    Set wb = Workbooks.Add(1)
    wb.Worksheets(1).Name = modConfig.SHEET_PARAMS
    SeedParamsSheet wb.Worksheets(modConfig.SHEET_PARAMS)

    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = modConfig.SHEET_SPEC_LIB
    SeedSpecLibSheet ws

    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = modConfig.SHEET_WEIGHT
    SeedWeightSheet ws

    wb.Worksheets(modConfig.SHEET_PARAMS).Activate
    modConfig.KillFileIfExists target
    wb.SaveAs target, xlOpenXMLWorkbook
    wb.Close SaveChanges:=False
    Set wb = Nothing
    Application.ScreenUpdating = True
    If Not prev Is Nothing Then prev.Activate

    InvalidateCache
    If StrComp(target, p, vbTextCompare) = 0 Then
        CopyFileTo p, m
    Else
        CopyFileTo m, p
    End If
    CreateConfigFile = True
    Exit Function

fail:
    On Error Resume Next
    Application.ScreenUpdating = True
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    CreateConfigFile = False
End Function

' 复制文件（目标只读时先解除；目标被 Excel 打开则跳过）
Private Function CopyFileTo(ByVal src As String, ByVal dst As String) As Boolean
    Dim attr As Long

    CopyFileTo = False
    If Len(src) = 0 Or Len(dst) = 0 Then Exit Function
    If StrComp(src, dst, vbTextCompare) = 0 Then Exit Function
    If Not modConfig.FileExists(src) Then Exit Function
    If modConfig.FileExists(dst) Then
        If IsWorkbookOpen(dst) Then Exit Function
    End If
    If Not EnsureParentDir(dst) Then Exit Function

    On Error Resume Next
    If modConfig.FileExists(dst) Then
        attr = GetAttr(dst)
        If (attr And vbReadOnly) = vbReadOnly Then
            SetAttr dst, vbNormal
            If Err.Number <> 0 Then
                Err.Clear
                Exit Function
            End If
        End If
    End If
    FileCopy src, dst
    CopyFileTo = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0
End Function

Private Function EnsureParentDir(ByVal filePath As String) As Boolean
    Dim d As String
    Dim i As Long

    EnsureParentDir = False
    If Len(filePath) = 0 Then Exit Function
    i = InStrRev(filePath, Application.PathSeparator)
    If i <= 1 Then Exit Function
    d = Left$(filePath, i - 1)
    If Len(Dir$(d, vbDirectory)) > 0 Then
        EnsureParentDir = True
        Exit Function
    End If
    On Error Resume Next
    MkDir d
    On Error GoTo 0
    EnsureParentDir = (Len(Dir$(d, vbDirectory)) > 0)
End Function

Public Function IsWorkbookOpen(ByVal path As String) As Boolean
    Dim wb As Workbook
    IsWorkbookOpen = False
    If Len(path) = 0 Then Exit Function
    On Error Resume Next
    For Each wb In Application.Workbooks
        If StrComp(wb.FullName, path, vbTextCompare) = 0 Then
            IsWorkbookOpen = True
            Exit Function
        End If
    Next wb
End Function

' ---------------------------------------------------------------------------
' 写入配置表的标准表头与默认值（供本模块与 modPanel 共用）
' ---------------------------------------------------------------------------
Public Sub SeedParamsSheet(ByVal ws As Worksheet)
    Dim labels As Variant
    Dim vals As Variant
    Dim i As Long

    labels = Array(modConfig.PARAM_MODE, modConfig.PARAM_KERF, modConfig.PARAM_REMNANT, _
                   modConfig.PARAM_STOCK, modConfig.PARAM_MIN_LEN, modConfig.PARAM_MAX_LEN, _
                   modConfig.PARAM_STEP, modConfig.PARAM_SLOTS)
    vals = Array(modConfig.MODE_DEFAULT, CStr(modConfig.KERF_DEFAULT), CStr(modConfig.REMNANT_DEFAULT), _
                 "6000", CStr(modConfig.MIN_LEN_DEFAULT), CStr(modConfig.MAX_LEN_DEFAULT), _
                 CStr(modConfig.STEP_DEFAULT), CStr(modConfig.SLOTS_DEFAULT))

    ws.Cells(1, 1).value = "参数"
    ws.Cells(1, 2).value = "值"
    ws.rows(1).Font.Bold = True
    For i = 0 To UBound(labels)
        ws.Cells(i + 2, 1).value = labels(i)
        ws.Cells(i + 2, 2).value = vals(i)
    Next i
    ws.Columns(1).ColumnWidth = 14
    ws.Columns(2).ColumnWidth = 18
End Sub

Public Sub SeedSpecLibSheet(ByVal ws As Worksheet)
    ws.Cells(1, 1).value = "型材规格"
    ws.Cells(1, 2).value = "来料长度"
    ws.Cells(1, 3).value = "状态"
    ws.Cells(1, 4).value = "备注"
    ws.Cells(1, 5).value = "新增"
    ws.rows(1).Font.Bold = True
    ws.Columns(1).ColumnWidth = 18
    ws.Columns(2).ColumnWidth = 12
    ws.Columns(3).ColumnWidth = 10
    ws.Columns(4).ColumnWidth = 20
    ws.Columns(5).ColumnWidth = 8
    On Error Resume Next
    ws.Cells(2, 1).AddComment "每行 = 一个型材规格 × 一个来料长度；状态填 在售 或 断货。"
    On Error GoTo 0
End Sub

Public Sub SeedWeightSheet(ByVal ws As Worksheet)
    ws.Cells(1, 1).value = "型材规格"
    ws.Cells(1, 2).value = "米重（kg/m）"
    ws.rows(1).Font.Bold = True
    ws.Columns(1).ColumnWidth = 18
    ws.Columns(2).ColumnWidth = 14
    On Error Resume Next
    ws.Cells(2, 1).AddComment "按「型材规格」登记米重（kg/m），用于提料单总重；缺米重时总重留空并告警。"
    On Error GoTo 0
End Sub

' ---------------------------------------------------------------------------
' 读取（只读打开 + 缓存）
' ---------------------------------------------------------------------------
Private Sub EnsureCache()
    Dim p As String
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim i As Long
    Dim label As String
    Dim opened As Boolean
    Dim stamp As Double

    p = ActivePath()
    If Len(p) = 0 Then
        InvalidateCache
        Exit Sub
    End If

    On Error Resume Next
    stamp = FileDateTime(p)
    On Error GoTo 0

    If Not (mCacheParams Is Nothing) Then
        If StrComp(mCachePath, p, vbTextCompare) = 0 Then
            If mCacheStamp = stamp Then Exit Sub
        End If
    End If

    Set mCacheParams = CreateObject("Scripting.Dictionary")
    Set mCacheSheets = CreateObject("Scripting.Dictionary")

    On Error GoTo fail
    Application.ScreenUpdating = False
    Set wb = OpenConfig(p, True, opened)
    For i = 1 To wb.Worksheets.Count
        mCacheSheets(CStr(wb.Worksheets(i).Name)) = True
    Next i
    If mCacheSheets.Exists(modConfig.SHEET_PARAMS) Then
        Set ws = wb.Worksheets(modConfig.SHEET_PARAMS)
        For i = 1 To 60
            label = Trim$(CStr(ws.Cells(i, 1).value))
            If Len(label) > 0 Then
                If Not mCacheParams.Exists(label) Then
                    mCacheParams(label) = Trim$(CStr(ws.Cells(i, 2).value))
                End If
            End If
        Next i
    End If
    If opened Then wb.Close SaveChanges:=False
    Application.ScreenUpdating = True

    mCachePath = p
    mCacheStamp = stamp
    Exit Sub

fail:
    On Error Resume Next
    Application.ScreenUpdating = True
    If opened And Not wb Is Nothing Then wb.Close SaveChanges:=False
    mCachePath = p
    mCacheStamp = stamp
End Sub

' 打开配置表：主实例已打开则复用；只读（数据访问）通路走常驻隐藏实例
' （T30，2026-12-05：主实例零窗口事件）；隐藏实例不可用时回退主实例。
Private Function OpenConfig(ByVal path As String, ByVal readOnly As Boolean, _
                            ByRef openedHere As Boolean) As Workbook
    Dim wb As Workbook
    Dim bg As Object
    Dim v As Variant

    openedHere = False

    ' 1) 主实例已打开：直接复用（零窗口事件，且读到内存中的最新编辑）
    On Error Resume Next
    For Each wb In Application.Workbooks
        If StrComp(wb.FullName, path, vbTextCompare) = 0 Then
            Set OpenConfig = wb
            Exit Function
        End If
    Next wb
    On Error GoTo 0

    ' 2) 只读（数据访问）通路：隐藏实例打开，不进入主实例窗口/Z 序
    If readOnly Then
        Set bg = modBgApp.BgApp()
        If Not bg Is Nothing Then
            Set wb = Nothing
            On Error Resume Next
            For Each v In bg.Workbooks
                If StrComp(CStr(v.FullName), path, vbTextCompare) = 0 Then
                    Set wb = v
                    Exit For
                End If
            Next v
            If wb Is Nothing Then
                Set wb = bg.Workbooks.Open(path, 0, True)
                openedHere = True
            End If
            On Error GoTo 0
            If Not wb Is Nothing Then
                Set OpenConfig = wb
                Exit Function
            End If
            Err.Clear
        End If
        ' 隐藏实例不可用：落到主实例回退
    End If

    ' 3) 读写通路（保存全局配置）/ 隐藏实例回退：保持主实例行为
    Set wb = Application.Workbooks.Open(path, 0, readOnly)
    openedHere = True
    On Error Resume Next
    ' T26b：主实例临时窗口建即隐（T30 后优化主链路不再走到这里，
    ' 仅保存/配置中心等显式动作或隐藏实例回退时使用）
    wb.Windows(1).Visible = False
    On Error GoTo 0
    Set OpenConfig = wb
End Function

Public Function GetParam(ByVal label As String) As String
    GetParam = ""
    EnsureCache
    If mCacheParams Is Nothing Then Exit Function
    If mCacheParams.Exists(label) Then GetParam = CStr(mCacheParams(label))
End Function

Public Function HasSheet(ByVal sheetName As String) As Boolean
    HasSheet = False
    EnsureCache
    If mCacheSheets Is Nothing Then Exit Function
    HasSheet = mCacheSheets.Exists(sheetName)
End Function

' 工作簿缺失该标签时回退全局；再缺失用内置默认
Public Function EffectiveParam(ByVal label As String, ByVal def As String) As String
    Dim v As String

    EffectiveParam = def
    v = WorkbookParam(label)
    If Len(v) > 0 Then
        EffectiveParam = v
        Exit Function
    End If
    v = GetParam(label)
    If Len(v) > 0 Then EffectiveParam = v
End Function

Private Function WorkbookParam(ByVal label As String) As String
    Dim ws As Worksheet
    Dim i As Long

    WorkbookParam = ""
    If IsTargetAddin() Then Exit Function
    On Error Resume Next
    Set ws = TargetWb().Worksheets(modConfig.SHEET_PARAMS)
    On Error GoTo 0
    If ws Is Nothing Then Exit Function

    For i = 1 To 60
        If Trim$(CStr(ws.Cells(i, 1).value)) = label Then
            WorkbookParam = Trim$(CStr(ws.Cells(i, 2).value))
            Exit Function
        End If
    Next i
End Function

Public Function WorkbookHasSheet(ByVal nm As String) As Boolean
    Dim ws As Worksheet

    WorkbookHasSheet = False
    If IsTargetAddin() Then Exit Function
    On Error Resume Next
    Set ws = TargetWb().Worksheets(nm)
    On Error GoTo 0
    WorkbookHasSheet = Not (ws Is Nothing)
End Function

' 工作簿配置表是否有数据（只有表头 = 空表，视为未设置，回退全局配置）
Public Function WorkbookSheetHasData(ByVal nm As String) As Boolean
    Dim ws As Worksheet
    Dim i As Long
    Dim lastRow As Long

    WorkbookSheetHasData = False
    If IsTargetAddin() Then Exit Function
    On Error Resume Next
    Set ws = TargetWb().Worksheets(nm)
    On Error GoTo 0
    If ws Is Nothing Then Exit Function

    If nm = modConfig.SHEET_PARAMS Then
        For i = 1 To 60
            If Len(Trim$(CStr(ws.Cells(i, 1).value))) > 0 Then
                If Len(Trim$(CStr(ws.Cells(i, 2).value))) > 0 Then
                    WorkbookSheetHasData = True
                    Exit Function
                End If
            End If
        Next i
    Else
        lastRow = ws.Cells(ws.rows.Count, 1).End(xlUp).row
        If lastRow >= 2 Then
            If Len(Trim$(CStr(ws.Cells(2, 1).value))) > 0 Then WorkbookSheetHasData = True
        End If
    End If
End Function

Public Function SheetSource(ByVal nm As String) As String
    If WorkbookSheetHasData(nm) Then
        SheetSource = "当前工作簿"
    ElseIf HasSheet(nm) Then
        SheetSource = "全局配置"
    Else
        SheetSource = "未设置"
    End If
End Function

Public Function SourceText() As String
    SourceText = "参数=" & SheetSource(modConfig.SHEET_PARAMS) & _
                 "，规格库=" & SheetSource(modConfig.SHEET_SPEC_LIB) & _
                 "，米重表=" & SheetSource(modConfig.SHEET_WEIGHT)
End Function

' 读取某表数据行（不含表头），每行按 maxCols 列返回 Variant 数组
Public Function ReadRows(ByVal nm As String, ByVal maxCols As Long) As Collection
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim res As Collection
    Dim r As Long
    Dim c As Long
    Dim lastRow As Long
    Dim arr() As Variant
    Dim p As String
    Dim opened As Boolean

    Set res = New Collection
    Set ReadRows = res
    p = ActivePath()
    If Len(p) = 0 Then Exit Function

    On Error GoTo fail
    Application.ScreenUpdating = False
    Set wb = OpenConfig(p, True, opened)
    Set ws = wb.Worksheets(nm)
    lastRow = ws.Cells(ws.rows.Count, 1).End(xlUp).row
    For r = 2 To lastRow
        ReDim arr(0 To maxCols - 1)
        For c = 1 To maxCols
            arr(c - 1) = ws.Cells(r, c).value
        Next c
        res.Add arr
    Next r
    If opened Then wb.Close SaveChanges:=False
    Application.ScreenUpdating = True
    Exit Function

fail:
    On Error Resume Next
    Application.ScreenUpdating = True
    If opened And Not wb Is Nothing Then wb.Close SaveChanges:=False
End Function

' 把全局「米重表」并入字典（工作簿缺米重表时使用）
Public Sub FillWeightDict(ByVal dict As Object)
    Dim rows As Collection
    Dim i As Long
    Dim a As Variant
    Dim spec As String

    Set rows = ReadRows(modConfig.SHEET_WEIGHT, 2)
    For i = 1 To rows.Count
        a = rows(i)
        spec = modData.NormSpecKey(a(0))
        If Len(spec) > 0 Then
            If IsNumeric(a(1)) Then
                If Not dict.Exists(spec) Then dict(spec) = CDbl(a(1))
            End If
        End If
    Next i
End Sub

' 把全局某表复制到目标工作簿（工作簿缺该表时用于临时输入簿）
Public Function CopyGlobalSheetTo(ByVal nm As String, ByVal wbDst As Workbook) As Boolean
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim dst As Worksheet
    Dim used As Range
    Dim p As String
    Dim opened As Boolean

    CopyGlobalSheetTo = False
    p = ActivePath()
    If Len(p) = 0 Then Exit Function

    On Error GoTo fail
    Application.ScreenUpdating = False
    Set wb = OpenConfig(p, True, opened)
    Set ws = wb.Worksheets(nm)
    Set dst = wbDst.Sheets.Add(After:=wbDst.Sheets(wbDst.Sheets.Count))
    dst.Name = nm
    Set used = ws.UsedRange
    dst.Range("A1").Resize(used.rows.Count, used.Columns.Count).value = used.value
    If opened Then wb.Close SaveChanges:=False
    Application.ScreenUpdating = True
    CopyGlobalSheetTo = True
    Exit Function

fail:
    On Error Resume Next
    Application.ScreenUpdating = True
    If opened And Not wb Is Nothing Then wb.Close SaveChanges:=False
End Function

' ---------------------------------------------------------------------------
' 写入
' ---------------------------------------------------------------------------
' params：参数标签→值；specs：Array(规格, 来料长度, 状态, 备注)；weights：Array(规格, 米重)
Public Function SaveAll(ByVal params As Object, ByVal specs As Collection, _
                        ByVal weights As Collection) As String
    Dim p As String
    Dim wb As Workbook
    Dim opened As Boolean
    Dim bakErr As String

    SaveAll = ""
    EnsureExists
    p = ActivePath()
    If Len(p) = 0 Then
        SaveAll = "未能创建全局配置表，请检查目录是否可写：" & vbCrLf & PrimaryPath()
        Exit Function
    End If

    ' 收口批次（2026-12-05）：保存前自动备份（保留最近 10 份）。
    ' 备份失败则中止保存：宁可不保存，也不做无历史的覆盖。
    bakErr = BackupConfigBeforeSave(p)
    If Len(bakErr) > 0 Then
        SaveAll = "自动备份失败，已取消保存：" & vbCrLf & bakErr
        Exit Function
    End If

    On Error GoTo fail
    Application.ScreenUpdating = False
    Set wb = OpenConfig(p, False, opened)
    If wb.readOnly Then
        If opened Then wb.Close SaveChanges:=False
        Application.ScreenUpdating = True
        SaveAll = "全局配置表当前以只读方式打开，无法保存。请关闭该文件后重试。"
        Exit Function
    End If
    If Not params Is Nothing Then Call WriteParamsTo(wb, params)
    If Not specs Is Nothing Then Call WriteSpecsTo(wb, specs)
    If Not weights Is Nothing Then Call WriteWeightsTo(wb, weights)
    wb.Save
    If opened Then wb.Close SaveChanges:=False
    Application.ScreenUpdating = True

    InvalidateCache
    EnsureExists          ' 同步镜像
    Exit Function

fail:
    Dim e As String
    e = Err.Description
    On Error Resume Next
    Application.ScreenUpdating = True
    If opened And Not wb Is Nothing Then wb.Close SaveChanges:=False
    SaveAll = "保存全局配置失败：" & e
End Function

' ---------------------------------------------------------------------------
' 收口批次（2026-12-05）：保存前自动备份
' 返回 "" = 成功或无需备份；非空 = 失败原因（SaveAll 应中止保存）
' ---------------------------------------------------------------------------
Private Function BackupConfigBeforeSave(ByVal p As String) As String
    Dim slash As Long
    Dim dirPart As String
    Dim filePart As String
    Dim baseName As String
    Dim dst As String
    Dim stamp As String
    Dim n As Long

    BackupConfigBeforeSave = ""
    dst = ""

    If Len(p) = 0 Then Exit Function
    If Not FileExists(p) Then Exit Function      ' 首次保存：没有可保护的历史

    On Error GoTo fail

    slash = InStrRev(p, Application.PathSeparator)
    If slash = 0 Then
        dirPart = ThisWorkbook.Path & Application.PathSeparator
        filePart = p
    Else
        dirPart = Left$(p, slash)
        filePart = Mid$(p, slash + 1)
    End If
    baseName = filePart
    If LCase$(Right$(baseName, 5)) = ".xlsx" Then
        baseName = Left$(baseName, Len(baseName) - 5)
    End If

    stamp = Format$(Now, "yyyymmdd_hhnnss")
    dst = dirPart & baseName & "_备份_" & stamp & ".xlsx"
    n = 1
    Do While FileExists(dst)
        dst = dirPart & baseName & "_备份_" & stamp & "_" & n & ".xlsx"
        n = n + 1
    Loop

    FileCopy p, dst
    PruneConfigBackups dirPart, baseName, 10
    Exit Function

fail:
    BackupConfigBeforeSave = "复制备份失败（" & p & " → " & dst & "）：" & Err.Description
End Function

' 只清理同基名的 _备份_*.xlsx，按文件名（时间戳）升序保留最近 keep 份
Private Sub PruneConfigBackups(ByVal dirPart As String, ByVal baseName As String, ByVal keep As Long)
    Dim names() As String
    Dim count As Long
    Dim nm As String
    Dim i As Long
    Dim j As Long
    Dim tmp As String

    On Error Resume Next
    nm = Dir$(dirPart & baseName & "_备份_*.xlsx")
    Do While Len(nm) > 0
        count = count + 1
        ReDim Preserve names(1 To count)
        names(count) = nm
        nm = Dir$
    Loop
    If count <= keep Then Exit Sub

    ' 文件名含 yyyymmdd_hhnnss，字典序即时间序；插入排序
    For i = 2 To count
        tmp = names(i)
        j = i - 1
        Do While j >= 1
            If names(j) <= tmp Then Exit Do
            names(j + 1) = names(j)
            j = j - 1
        Loop
        names(j + 1) = tmp
    Next i

    For i = 1 To count - keep
        Kill dirPart & names(i)
    Next i
End Sub

' 把配置写入当前工作簿；onlyExisting=True 时只覆盖已存在的表
Public Function ApplyToWorkbook(ByVal params As Object, ByVal specs As Collection, _
                                ByVal weights As Collection, ByVal onlyExisting As Boolean) As String
    Dim wb As Workbook
    Dim info As String

    ApplyToWorkbook = ""
    gLastApplyInfo = ""
    If IsTargetAddin() Then
        ApplyToWorkbook = "请先打开一个业务工作簿。"
        Exit Function
    End If
    Set wb = TargetWb()

    On Error GoTo fail
    If Not params Is Nothing Then
        If (Not onlyExisting) Or WorkbookHasSheet(modConfig.SHEET_PARAMS) Then
            WriteParamsTo wb, params
            info = info & " 参数"
        End If
    End If
    If Not specs Is Nothing Then
        If (Not onlyExisting) Or WorkbookHasSheet(modConfig.SHEET_SPEC_LIB) Then
            WriteSpecsTo wb, specs
            info = info & " 规格库"
        End If
    End If
    If Not weights Is Nothing Then
        If (Not onlyExisting) Or WorkbookHasSheet(modConfig.SHEET_WEIGHT) Then
            WriteWeightsTo wb, weights
            info = info & " 米重表"
        End If
    End If
    gLastApplyInfo = info
    Exit Function

fail:
    ApplyToWorkbook = "写入工作簿失败：" & Err.Description
End Function

Private Function EnsureSheet(ByVal wb As Workbook, ByVal nm As String) As Worksheet
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = wb.Worksheets(nm)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = nm
    End If
    If Len(Trim$(CStr(ws.Cells(1, 1).value))) = 0 Then
        Select Case nm
            Case modConfig.SHEET_PARAMS
                SeedParamsSheet ws
            Case modConfig.SHEET_SPEC_LIB
                SeedSpecLibSheet ws
            Case modConfig.SHEET_WEIGHT
                SeedWeightSheet ws
        End Select
    End If
    Set EnsureSheet = ws
End Function

Private Sub WriteParamsTo(ByVal wb As Workbook, ByVal params As Object)
    Dim ws As Worksheet
    Dim labels As Variant
    Dim i As Long
    Dim r As Long
    Dim label As String
    Dim found As Boolean

    Set ws = EnsureSheet(wb, modConfig.SHEET_PARAMS)
    labels = Array(modConfig.PARAM_MODE, modConfig.PARAM_KERF, modConfig.PARAM_REMNANT, _
                   modConfig.PARAM_STOCK, modConfig.PARAM_MIN_LEN, modConfig.PARAM_MAX_LEN, _
                   modConfig.PARAM_STEP, modConfig.PARAM_SLOTS)
    For i = LBound(labels) To UBound(labels)
        label = CStr(labels(i))
        If params.Exists(label) Then
            found = False
            For r = 1 To 80
                If Trim$(CStr(ws.Cells(r, 1).value)) = label Then
                    ws.Cells(r, 2).value = params(label)
                    found = True
                    Exit For
                End If
            Next r
            If Not found Then
                r = ws.Cells(ws.rows.Count, 1).End(xlUp).row + 1
                If r < 2 Then r = 2
                ws.Cells(r, 1).value = label
                ws.Cells(r, 2).value = params(label)
            End If
        End If
    Next i
End Sub

Private Sub WriteSpecsTo(ByVal wb As Workbook, ByVal specs As Collection)
    Dim ws As Worksheet
    Dim oldMark As Object
    Dim a As Variant
    Dim i As Long
    Dim r As Long
    Dim lastRow As Long
    Dim spec As String

    Set ws = EnsureSheet(wb, modConfig.SHEET_SPEC_LIB)

    ' 保留原有的「新增」标记列
    Set oldMark = CreateObject("Scripting.Dictionary")
    lastRow = ws.Cells(ws.rows.Count, 1).End(xlUp).row
    For r = 2 To lastRow
        spec = Trim$(CStr(ws.Cells(r, 1).value))
        If Len(spec) > 0 Then
            If Not oldMark.Exists(spec) Then oldMark(spec) = CStr(ws.Cells(r, 5).value)
        End If
    Next r

    ws.Range(ws.Cells(2, 1), ws.Cells(ws.rows.Count, 5)).ClearContents
    For i = 1 To specs.Count
        a = specs(i)
        ws.Cells(i + 1, 1).value = a(0)
        ws.Cells(i + 1, 2).value = a(1)
        ws.Cells(i + 1, 3).value = a(2)
        ws.Cells(i + 1, 4).value = a(3)
        spec = CStr(a(0))
        If oldMark.Exists(spec) Then ws.Cells(i + 1, 5).value = oldMark(spec)
    Next i
End Sub

Private Sub WriteWeightsTo(ByVal wb As Workbook, ByVal weights As Collection)
    Dim ws As Worksheet
    Dim a As Variant
    Dim i As Long

    Set ws = EnsureSheet(wb, modConfig.SHEET_WEIGHT)
    ws.Range(ws.Cells(2, 1), ws.Cells(ws.rows.Count, 2)).ClearContents
    For i = 1 To weights.Count
        a = weights(i)
        ws.Cells(i + 1, 1).value = a(0)
        If IsNumeric(a(1)) Then
            ws.Cells(i + 1, 2).value = CDbl(a(1))
        Else
            ws.Cells(i + 1, 2).value = a(1)
        End If
    Next i
End Sub

' ---------------------------------------------------------------------------
' 自动化测试入口
' ---------------------------------------------------------------------------
Public Function TestInfo() As String
    EnsureExists
    TestInfo = "primary=" & PrimaryPath() & "|mirror=" & MirrorPath() & _
               "|active=" & ActivePath() & _
               "|params=" & CStr(HasSheet(modConfig.SHEET_PARAMS)) & _
               "|spec=" & CStr(HasSheet(modConfig.SHEET_SPEC_LIB)) & _
               "|weight=" & CStr(HasSheet(modConfig.SHEET_WEIGHT))
End Function

' 写单个参数到全局（供自动化测试构造前置条件）
Public Function TestWriteParam(ByVal label As String, ByVal value As String) As String
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d(label) = value
    TestWriteParam = SaveAll(d, Nothing, Nothing)
End Function

' 读全局某参数（供自动化测试断言）
Public Function TestReadParam(ByVal label As String) As String
    TestReadParam = GetParam(label)
End Function

' 读全局某表的数据行数（供自动化测试断言）
Public Function TestRowCount(ByVal nm As String) As Long
    Dim rows As Collection
    Set rows = ReadRows(nm, 1)
    TestRowCount = rows.Count
End Function
