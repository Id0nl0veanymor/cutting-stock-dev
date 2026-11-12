Attribute VB_Name = "modData"
'*****************************************************************************
' modData.bas  -  B 通道 Excel 壳：取数 / 临时契约输入 xlsx / JSON 写回
'*****************************************************************************
' 设计依据：《架构设计_A内核收口_BExcel壳.md》 §4.3、§4.5
' 数据流（单向）：Excel 取数 → 临时输入 xlsx（C 契约列名）→ exe → JSON → 写回三 sheet。
' 口径（§4.5 提料单，账实相符，不移植 VBA 记账缺陷）：
'   - 总重 = 来料长度/1000 × 根数 × 米重（整支来料实重，采购口径）；
'   - 米重按【型材规格】查「米重表」sheet；缺表/未登记 → 米重与总重留空 + 告警；
'   - 利用率一律用 JSON 真值（不移植 +50/-0.5 虚高记账）。
' 硬约束：输出工作簿任何位置不得出现「新增」二字（该标记只允许在输入规格库）。
'*****************************************************************************

Option Explicit

' 项目信息（从「参数」sheet 读，供优化方案/提料单抬头）
Public gProjectName As String
Public gProjectNo As String

' 米重表内存字典（spec → 米重 kg/m）
Private mWeightDict As Object

' ---------------------------------------------------------------------------
' 一键优化：取数 → 启动 exe → 轮询等待 → 写回（主入口，绑按钮）
' ---------------------------------------------------------------------------
Public Sub 一键优化()
    Dim inputPath As String
    Dim ok As Boolean
    Dim rc As Long
    Dim cancelMsg As String

    On Error GoTo fail

    ' 并发保护：面板或工具栏已有计算在跑时拒绝重复启动
    If modRunner.gPid > 0 Then
        MsgBox "求解进程尚在运行（可从面板或工具栏点「停止计算」终止），" & _
               "请等待完成后再启动新的计算。", vbExclamation, modConfig.APP_TITLE
        Exit Sub
    End If

    Application.ScreenUpdating = False

    ' 1) 读运行参数（模式/锯缝/…；三模式下拉默认 spec）
    LoadRunParams

    ' 2) 取数生成临时契约输入 xlsx（空需求/非法值内部 MsgBox 拒绝）
    inputPath = ExportInput(modConfig.TempDir())
    If Len(inputPath) = 0 Then GoTo done

    ' 3) 启动打包 exe（WMI，命令行=文件进/JSON 出 + 进度边车）
    ok = modRunner.RunOptimize(inputPath, modConfig.TempResultPath(), modConfig.TempProgressPath())
    If Not ok Then GoTo done

    ' 4) 轮询等待（DoEvents + 200ms；停止按钮可随时 taskkill）
    rc = modRunner.WaitFinish(modConfig.RUN_TIMEOUT_SEC)
    modRunner.ClearStatusBar

    Select Case rc
        Case 0   ' @DONE ok：读取 JSON 并写回三 sheet
            If Not modRunner.LoadResultJson() Then
                MsgBox "求解成功但未找到结果 JSON 文件：" & vbCrLf & _
                       modConfig.TempResultPath(), vbExclamation, modConfig.APP_TITLE
                GoTo done
            End If
            Dim errDesc As String
            errDesc = WriteBack(modRunner.gResultJson)
            If Len(errDesc) > 0 Then
                MsgBox "结果写回失败：" & vbCrLf & errDesc, vbExclamation, modConfig.APP_TITLE
            Else
                MsgBox "优化完成。" & vbCrLf & _
                       "结果已写入：优化方案 / 提料单 / 汇总与告警", _
                       vbInformation, modConfig.APP_TITLE
            End If
        Case 1   ' 已取消（taskkill / 优雅 stopped / 进程消失无 @DONE）：不写回
            cancelMsg = "计算已取消，本次结果不写回（对齐原程序：停止即弃）。"
            If Len(modRunner.gDoneMessage) > 0 Then cancelMsg = cancelMsg & vbCrLf & modRunner.gDoneMessage
            MsgBox cancelMsg, vbInformation, modConfig.APP_TITLE
        Case 2   ' 求解错误：不写回
            MsgBox "求解失败：" & vbCrLf & modRunner.gDoneMessage, vbExclamation, modConfig.APP_TITLE
        Case 3   ' 超时：进程仍在跑，提示用户手动停止
            MsgBox "计算超时（超过 " & CStr(modConfig.RUN_TIMEOUT_SEC) & " 秒），" & _
                   "未写回。可在再次运行后点击「停止」按钮终止进程。", _
                   vbExclamation, modConfig.APP_TITLE
    End Select

done:
    Application.StatusBar = False
    Application.ScreenUpdating = True
    Exit Sub

fail:
    Application.StatusBar = False
    Application.ScreenUpdating = True
    MsgBox "运行出错：" & vbCrLf & Err.Description, vbExclamation, modConfig.APP_TITLE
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
    gProjectName = ""
    gProjectNo = ""

    Dim found As Boolean
    found = False
    For i = 1 To ThisWorkbook.Sheets.Count
        If ThisWorkbook.Sheets(i).Name = modConfig.SHEET_PARAMS Then found = True
    Next i
    If Not found Then Exit Sub

    Set ws = ThisWorkbook.Sheets(modConfig.SHEET_PARAMS)
    For i = 1 To 30
        label = Trim$(CStr(ws.Cells(i, 1).Value))
        v = Trim$(CStr(ws.Cells(i, 2).Value))
        If Len(label) = 0 Then Exit For
        Select Case label
            Case modConfig.PARAM_MODE
                If v = modConfig.MODE_FIXED Or v = modConfig.MODE_VARIABLE Or v = modConfig.MODE_SPEC Then
                    modRunner.gMode = v
                Else
                    MsgBox "参数表「模式」值 """ & v & """ 无效（应为 spec/fixed/variable），已按 spec 运行。", _
                           vbExclamation, modConfig.APP_TITLE
                End If
            Case modConfig.PARAM_KERF:        If IsNumeric(v) Then modRunner.gKerf = CLng(Val(v))
            Case modConfig.PARAM_REMNANT:     If IsNumeric(v) Then modRunner.gRemnant = CLng(Val(v))
            Case modConfig.PARAM_STOCK:       modRunner.gStockList = Replace(Replace(Replace(v, ",", " "), "，", " "), "、", " ")
            Case modConfig.PARAM_MIN_LEN:     If IsNumeric(v) Then modRunner.gMinLen = CLng(Val(v))
            Case modConfig.PARAM_MAX_LEN:     If IsNumeric(v) Then modRunner.gMaxLen = CLng(Val(v))
            Case modConfig.PARAM_STEP:        If IsNumeric(v) Then modRunner.gStepLen = CLng(Val(v))
            Case modConfig.PARAM_SLOTS:       If IsNumeric(v) Then modRunner.gSlots = CLng(Val(v))
            Case modConfig.PARAM_PROJECT_NAME: gProjectName = v
            Case modConfig.PARAM_PROJECT_NO:   gProjectNo = v
        End Select
    Next i
End Sub

' ---------------------------------------------------------------------------
' ExportInput：从输入 sheet 取数生成临时契约输入 xlsx。
' 临时工作簿：sheet「型材汇总」(C 契约列名) + 「规格库」副本 + 「米重表」副本。
' 返回临时文件完整路径；取数失败/校验拒绝时 MsgBox 并返回 ""。
' ---------------------------------------------------------------------------
Public Function ExportInput(ByVal tmpDir As String) As String
    Dim srcWs As Worksheet
    Dim wbNew As Workbook
    Dim dstWs As Worksheet
    Dim outPath As String
    Dim r As Long
    Dim headerRow As Long

    ExportInput = ""

    ' --- 定位输入 sheet：优先「型材需求」，兼容旧版「型材汇总」 ---
    Set srcWs = GetSheetByName(modConfig.SHEET_INPUT_PRIMARY)
    If srcWs Is Nothing Then Set srcWs = GetSheetByName(modConfig.SHEET_INPUT_FALLBACK)
    If srcWs Is Nothing Then
        MsgBox "找不到输入数据表「" & modConfig.SHEET_INPUT_PRIMARY & _
               "」（或兼容名「" & modConfig.SHEET_INPUT_FALLBACK & "」）。", _
               vbExclamation, modConfig.APP_TITLE
        Exit Function
    End If

    ' --- 定位表头行（前 10 行内按别名找 编号+长度+数量）---
    Dim colNumber As Long, colName As Long, colSpec As Long, colLength As Long
    Dim colQty As Long, colAngle As Long, colColor As Long, colStock As Long
    If Not FindHeader(srcWs, headerRow, colNumber, colName, colSpec, colLength, _
                      colQty, colAngle, colColor, colStock) Then
        MsgBox "在「" & srcWs.Name & "」中未找到表头（需要 编号/长度/数量 列）。", _
               vbExclamation, modConfig.APP_TITLE
        Exit Function
    End If

    ' --- 读数据行并校验 ---
    Dim dataRows As Collection
    Set dataRows = New Collection
    Dim lastRow As Long
    lastRow = srcWs.Cells(srcWs.Rows.Count, colNumber).End(xlUp).Row
    If lastRow <= headerRow Then
        MsgBox "「" & srcWs.Name & "」中没有数据行。", vbExclamation, modConfig.APP_TITLE
        Exit Function
    End If

    Dim rec(1 To 8) As Variant    ' number,name,spec,length,qty,angle,color,stock
    For r = headerRow + 1 To lastRow
        rec(1) = Trim$(CStr(srcWs.Cells(r, colNumber).Value))
        rec(2) = Trim$(CStr(srcWs.Cells(r, colName).Value))
        rec(3) = Trim$(CStr(srcWs.Cells(r, colSpec).Value))
        rec(4) = srcWs.Cells(r, colLength).Value
        rec(5) = srcWs.Cells(r, colQty).Value
        rec(6) = Trim$(CStr(srcWs.Cells(r, colAngle).Value))
        rec(7) = Trim$(CStr(srcWs.Cells(r, colColor).Value))
        rec(8) = Trim$(CStr(srcWs.Cells(r, colStock).Value))

        ' 整行全空跳过
        If Len(rec(1)) > 0 Or Len(rec(2)) > 0 Or Len(rec(3)) > 0 Or _
           Len(rec(6)) > 0 Or Len(rec(7)) > 0 Or Len(rec(8)) > 0 Or _
           IsNumeric(rec(4)) Or IsNumeric(rec(5)) Then
            If Len(rec(1)) = 0 Then
                MsgBox "第 " & CStr(r) & " 行「型材编号」为空，请修正后重试。", _
                       vbExclamation, modConfig.APP_TITLE
                Exit Function
            End If
            If Not IsNumeric(rec(4)) Or Val(rec(4)) <= 0 Then
                MsgBox "第 " & CStr(r) & " 行切割长度 """ & CStr(rec(4)) & """ 无效（须为正数）。", _
                       vbExclamation, modConfig.APP_TITLE
                Exit Function
            End If
            If Not IsNumeric(rec(5)) Or Val(rec(5)) <= 0 Or Val(rec(5)) <> Int(Val(rec(5))) Then
                MsgBox "第 " & CStr(r) & " 行型材数量 """ & CStr(rec(5)) & """ 无效（须为正整数）。", _
                       vbExclamation, modConfig.APP_TITLE
                Exit Function
            End If
            dataRows.Add Array(rec(1), rec(2), rec(3), CLng(Val(rec(4))), CLng(Val(rec(5))), _
                               rec(6), rec(7), rec(8))
        End If
    Next r
    If dataRows.Count = 0 Then
        MsgBox "「" & srcWs.Name & "」中没有有效数据行。", vbExclamation, modConfig.APP_TITLE
        Exit Function
    End If

    ' --- 生成临时工作簿（新建而非打开源簿，避免污染用户工作簿）---
    outPath = tmpDir & "contract_input.xlsx"
    modConfig.KillFileIfExists outPath

    On Error GoTo buildFail
    Set wbNew = Workbooks.Add(1)          ' 单 sheet 新簿
    Set dstWs = wbNew.Sheets(1)
    dstWs.Name = "型材汇总"               ' 与 multi_profile.read_input 的首选 sheet 名一致

    ' 表头：C 契约规范列名（§4 交接文档，全部命中 multi_profile 别名表）
    dstWs.Cells(1, 1).Value = modConfig.COL_NUMBER
    dstWs.Cells(1, 2).Value = modConfig.COL_NAME
    dstWs.Cells(1, 3).Value = modConfig.COL_SPEC
    dstWs.Cells(1, 4).Value = modConfig.COL_LENGTH
    dstWs.Cells(1, 5).Value = modConfig.COL_QTY
    dstWs.Cells(1, 6).Value = modConfig.COL_ANGLE
    dstWs.Cells(1, 7).Value = modConfig.COL_COLOR
    dstWs.Cells(1, 8).Value = modConfig.COL_STOCK_OVERRIDE

    For r = 1 To dataRows.Count
        Dim arr As Variant
        arr = dataRows(r)
        Dim c As Long
        For c = 1 To 8
            dstWs.Cells(r + 1, c).Value = arr(c - 1)    ' Array() 为 0 起始数组，第 c 列取 arr(c-1)
        Next c
    Next r

    ' 「规格库」副本（无则不建；spec 模式选型数据源）
    CopySheetIfExists ThisWorkbook, modConfig.SHEET_SPEC_LIB, wbNew
    ' 「米重表」副本（无则不建；exe 不消费，B 侧写回提料单用）
    CopySheetIfExists ThisWorkbook, modConfig.SHEET_WEIGHT, wbNew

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
    MsgBox "生成临时输入文件失败：" & vbCrLf & buildErr, _
           vbExclamation, modConfig.APP_TITLE
End Function

' 按 sheet 名取工作表（不存在返回 Nothing）
Private Function GetSheetByName(ByVal nm As String) As Worksheet
    Dim i As Long
    For i = 1 To ThisWorkbook.Sheets.Count
        If ThisWorkbook.Sheets(i).Name = nm Then
            Set GetSheetByName = ThisWorkbook.Sheets(i)
            Exit Function
        End If
    Next i
End Function

' 在前 10 行中定位表头（含全角空格清洗）；按别名匹配列号。
' 最少要有 编号 + 长度 + 数量 三列（与 multi_profile._map_header 同口径）。
Private Function FindHeader(ws As Worksheet, ByRef headerRow As Long, _
                            ByRef colNumber As Long, ByRef colName As Long, _
                            ByRef colSpec As Long, ByRef colLength As Long, _
                            ByRef colQty As Long, ByRef colAngle As Long, _
                            ByRef colColor As Long, ByRef colStock As Long) As Boolean
    Dim r As Long, c As Long
    Dim h As String
    For r = 1 To 10
        colNumber = 0: colName = 0: colSpec = 0: colLength = 0
        colQty = 0: colAngle = 0: colColor = 0: colStock = 0
        For c = 1 To ws.UsedRange.Columns.Count + 4
            h = CleanHeader(CStr(ws.Cells(r, c).Value))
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

' 把源工作簿的 sheet 值复制到新工作簿（无该 sheet 则不建）
Private Sub CopySheetIfExists(ByVal wbSrc As Workbook, ByVal nm As String, ByVal wbDst As Workbook)
    Dim ws As Worksheet
    Dim i As Long
    Dim used As Range
    Dim dst As Worksheet
    For i = 1 To wbSrc.Sheets.Count
        If wbSrc.Sheets(i).Name = nm Then
            Set ws = wbSrc.Sheets(i)
            Set dst = wbDst.Sheets.Add(After:=wbDst.Sheets(wbDst.Sheets.Count))
            dst.Name = nm
            Set used = ws.UsedRange
            dst.Range("A1").Resize(used.Rows.Count, used.Columns.Count).Value = used.Value
            Exit Sub
        End If
    Next i
End Sub

' ---------------------------------------------------------------------------
' WriteBack：ParseJson → 三 sheet 全量重建（每次覆盖，不加任何标记列）。
' 排版交给 modLayout。返回 "" 或错误描述。
' ---------------------------------------------------------------------------
Public Function WriteBack(ByVal jsonText As String) As String
    Dim root As Object
    Dim groups As Object
    Dim summary As Object

    On Error GoTo fail

    ' 1) 解析 JSON（JsonConverter，第三方原样引入）
    Set root = JsonConverter.ParseJson(jsonText)

    ' 2) 载入米重表字典（按型材规格）
    LoadWeightDict

    ' 3) 收集告警：JSON warnings + 运行期 @WARN + 米重缺失告警
    Dim alerts As Collection
    Set alerts = New Collection
    Dim jw As Variant
    If Not IsNull(root("warnings")) Then
        For Each jw In root("warnings")
            alerts.Add CStr(jw)
        Next jw
    End If
    If Not modRunner.gWarnings Is Nothing Then
        Dim w As Variant
        For Each w In modRunner.gWarnings
            alerts.Add CStr(w)
        Next w
    End If

    ' 4) 重建三个输出 sheet（顺序：优化方案 / 提料单 / 汇总与告警）
    Application.DisplayAlerts = False
    RebuildSheet modConfig.SHEET_PLAN
    RebuildSheet modConfig.SHEET_PICKUP
    RebuildSheet modConfig.SHEET_SUMMARY
    Application.DisplayAlerts = True

    ' --- 优化方案：groups[]（排版见 modLayout.LayoutPlanSheet）---
    Dim wsPlan As Worksheet
    Set wsPlan = ThisWorkbook.Sheets(modConfig.SHEET_PLAN)
    Set groups = root("groups")
    WritePlanGroups wsPlan, groups

    ' --- 提料单：summary.stock_summary + 米重表查询（§4.5 口径）---
    Dim wsPickup As Worksheet
    Set wsPickup = ThisWorkbook.Sheets(modConfig.SHEET_PICKUP)
    Set summary = root("summary")
    WritePickupRows wsPickup, summary("stock_summary"), alerts

    ' --- 汇总与告警 ---
    Dim wsSummary As Worksheet
    Set wsSummary = ThisWorkbook.Sheets(modConfig.SHEET_SUMMARY)
    WriteSummaryRows wsSummary, root, alerts

    ' 5) 排版（modLayout 负责版式与页面设置）
    modLayout.LayoutPlanSheet wsPlan
    modLayout.LayoutPickupSheet wsPickup
    modLayout.LayoutSummarySheet wsSummary

    WriteBack = ""
    Exit Function

fail:
    Dim errDsc As String
    errDsc = Err.Description            ' 先取描述：On Error 语句会重置 Err
    On Error Resume Next
    Application.DisplayAlerts = True
    On Error GoTo 0
    WriteBack = "JSON 解析或写回出错：" & errDsc & _
                "（若为损坏 JSON，请检查求解程序输出）"
End Function

' 删除同名 sheet（存在时）并新建空白 sheet
Private Sub RebuildSheet(ByVal nm As String)
    Dim i As Long
    For i = ThisWorkbook.Sheets.Count To 1 Step -1
        If ThisWorkbook.Sheets(i).Name = nm Then
            ThisWorkbook.Sheets(i).Delete
        End If
    Next i
    ThisWorkbook.Sheets.Add After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count)
    ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count).Name = nm
End Sub

' 米重表 → 字典（spec → kg/m）。缺表时字典为空（后续逐条告警）。
Private Sub LoadWeightDict()
    Dim ws As Worksheet
    Dim r As Long
    Dim spec As String
    Dim w As Variant

    Set mWeightDict = CreateObject("Scripting.Dictionary")
    Set ws = GetSheetByName(modConfig.SHEET_WEIGHT)
    If ws Is Nothing Then Exit Sub

    For r = 2 To ws.Cells(ws.Rows.Count, modConfig.WEIGHT_COL_SPEC).End(xlUp).Row
        spec = Trim$(CStr(ws.Cells(r, modConfig.WEIGHT_COL_SPEC).Value))
        w = ws.Cells(r, modConfig.WEIGHT_COL_WEIGHT).Value
        If Len(spec) > 0 And IsNumeric(w) Then
            mWeightDict(spec) = CDbl(w)
        End If
    Next r
End Sub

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
' 每组块：型材名称/编号/颜色/锯缝 → 需求明细 → 表头 → 方案行 → 合计行
' ---------------------------------------------------------------------------
Private Sub WritePlanGroups(ByVal ws As Worksheet, ByVal groups As Object)
    Dim r As Long
    Dim g As Object
    Dim b As Object
    Dim i As Long
    Dim utilVal As Double

    ' A1:H1 标题
    ws.Cells(1, 1).Value = "优化下料表"
    ' 第 2 行项目信息
    ws.Cells(2, 1).Value = "项目名称:"
    ws.Cells(2, 2).Value = gProjectName
    ws.Cells(2, 4).Value = "项目编号:"
    ws.Cells(2, 5).Value = gProjectNo

    r = 4
    For Each g In groups
        If JsonStr(g("error")) <> "" Then
            ' 失败组块：头部 + 失败原因（与 write_excel 的失败块同构）
            ws.Cells(r, 1).Value = "型材名称:"
            ws.Cells(r, 2).Value = JsonStr(g("name"))
            ws.Cells(r, 3).Value = "编号:"
            ws.Cells(r, 4).Value = JsonStr(g("number"))
            ws.Cells(r, 5).Value = "颜色:"
            ws.Cells(r, 6).Value = JsonStr(g("color"))
            r = r + 1
            ws.Cells(r, 1).Value = "求解失败:"
            ws.Cells(r, 2).Value = JsonStr(g("error"))
            r = r + 2
        Else
            ' 组头
            ws.Cells(r, 1).Value = "型材名称:"
            ws.Cells(r, 2).Value = JsonStr(g("name"))
            ws.Cells(r, 3).Value = "编号:"
            ws.Cells(r, 4).Value = JsonStr(g("number"))
            ws.Cells(r, 5).Value = "颜色:"
            ws.Cells(r, 6).Value = JsonStr(g("color"))
            ws.Cells(r, 7).Value = "锯缝:"
            ws.Cells(r, 8).Value = modRunner.gKerf
            r = r + 1
            ' 需求明细（demand 长度→件数，长度降序）
            ws.Cells(r, 1).Value = "需求明细:"
            ws.Cells(r, 2).Value = DemandText(g("demand"))
            r = r + 1
            ' 方案表头
            ws.Cells(r, 1).Value = "序号"
            ws.Cells(r, 2).Value = "下料方案"
            ws.Cells(r, 5).Value = "长度"
            ws.Cells(r, 6).Value = "数量"
            ws.Cells(r, 7).Value = "余料"
            ws.Cells(r, 8).Value = "利用率"
            r = r + 1
            ' 方案行（B:D 合并交排版处理；利用率=真值，无 +50 虚高）
            i = 0
            For Each b In g("bars")
                i = i + 1
                ws.Cells(r, 1).Value = CStr(i) & "#"
                ws.Cells(r, 2).Value = JsonStr(b("text"))
                ws.Cells(r, 5).Value = CDbl(b("bar_len"))
                ws.Cells(r, 6).Value = CLng(b("times"))
                If JsonStr(b("waste_tag")) = "" Then
                    ws.Cells(r, 7).Value = CLng(b("waste"))
                Else
                    ws.Cells(r, 7).Value = CLng(b("waste")) & "（" & JsonStr(b("waste_tag")) & "）"
                End If
                If CDbl(b("bar_len")) > 0 Then
                    utilVal = (CDbl(b("bar_len")) - CDbl(b("waste"))) / CDbl(b("bar_len"))
                Else
                    utilVal = 0
                End If
                ws.Cells(r, 8).Value = utilVal
                ws.Cells(r, 8).NumberFormat = "0.00%"
                r = r + 1
            Next b
            ' 合计行：支数合计 / 总原料 / 组利用率（JSON 真值）
            ws.Cells(r, 1).Value = "支数合计:"
            ws.Cells(r, 4).Value = CLng(g("total_bars"))
            ws.Cells(r, 5).Value = "总原料:"
            ws.Cells(r, 6).Value = CLng(g("material_total"))
            ws.Cells(r, 7).Value = "组利用率:"
            ws.Cells(r, 8).Value = CDbl(g("utilization"))
            ws.Cells(r, 8).NumberFormat = "0.00%"
            r = r + 2
        End If
    Next g
End Sub

' demand（字符串键→件数）转 "[5800X2] [920X1]"，长度降序
Private Function DemandText(ByVal demand As Object) As String
    Dim keys() As Variant
    Dim i As Long, j As Long
    Dim t As Variant
    Dim s As String

    If demand Is Nothing Then Exit Function
    keys = demand.Keys
    ' 冒泡降序（键为字符串形式的整数长度）
    For i = LBound(keys) To UBound(keys) - 1
        For j = i + 1 To UBound(keys)
            If CDbl(keys(j)) > CDbl(keys(i)) Then
                t = keys(i): keys(i) = keys(j): keys(j) = t
            End If
        Next j
    Next i
    For i = LBound(keys) To UBound(keys)
        s = s & IIf(Len(s) > 0, " ", "") & "[" & keys(i) & "X" & CStr(demand(keys(i))) & "]"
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
    ws.Cells(1, 1).Value = "型材备料单"

    ' 项目信息行
    ws.Cells(2, 1).Value = "项目名称：" & gProjectName
    ws.Cells(2, 4).Value = "项目编号：" & gProjectNo

    ' 表头行（§4.5 列：序号｜型材规格｜来料长度｜根数｜单位｜米重｜总重）
    ws.Cells(3, 1).Value = "序号"
    ws.Cells(3, 2).Value = "型材规格"
    ws.Cells(3, 3).Value = "来料长度"
    ws.Cells(3, 4).Value = "根数"
    ws.Cells(3, 5).Value = "单位"
    ws.Cells(3, 6).Value = "米重"
    ws.Cells(3, 7).Value = "总重"

    r = 4
    i = 0
    sumBars = 0
    sumWeight = 0
    hasWeight = False
    For Each s In stockSummary
        i = i + 1
        spec = JsonStr(s("spec"))
        barLen = CDbl(s("bar_len"))
        barsCnt = CDbl(s("bars"))
        ws.Cells(r, 1).Value = i
        ws.Cells(r, 2).Value = spec
        ws.Cells(r, 3).Value = barLen
        ws.Cells(r, 4).Value = barsCnt
        ws.Cells(r, 5).Value = "支"

        If mWeightDict.Exists(spec) Then
            weight = mWeightDict(spec)
            ws.Cells(r, 6).Value = weight
            ' 本实现口径：整支来料实重 = 来料长度/1000 × 根数 × 米重
            ' （不移植 VBA 原式 件长/1000×采购支数×米重 的记账缺陷）
            totalWeight = barLen / 1000# * barsCnt * CDbl(weight)
            ws.Cells(r, 7).Value = totalWeight
            sumWeight = sumWeight + totalWeight
            hasWeight = True
        Else
            ' 缺米重：留空 + 告警（§4.5）
            ws.Cells(r, 6).Value = ""
            ws.Cells(r, 7).Value = ""
            alerts.Add "型材规格 " & spec & " 缺米重，总重未计"
        End If
        sumBars = sumBars + barsCnt
        r = r + 1
    Next s

    ' 合计行：SUM 根数与总重
    If i > 0 Then
        ws.Cells(r, 1).Value = "合计"
        ws.Cells(r, 4).Value = sumBars
        If hasWeight Then
            ws.Cells(r, 7).Value = sumWeight
            ws.Cells(r, 7).NumberFormat = "0.00"
        Else
            ws.Cells(r, 7).Value = ""
        End If
        r = r + 1
    End If

    ' 签名栏目行（照 XCTL「型材提料签名栏目」移植：设计/校对/审核/仓库/采购/领料）
    r = r + 1
    ws.Cells(r, 1).Value = "设计:"
    ws.Cells(r, 3).Value = "校对:"
    ws.Cells(r, 4).Value = "审核:"
    ws.Cells(r, 6).Value = "仓库:"
    ws.Cells(r, 8).Value = "采购:"
    ws.Cells(r, 10).Value = "领料:"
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

    ws.Cells(1, 1).Value = "汇总与告警"
    r = 3

    ' ① 各组利用率表（组名/编号/颜色/支数/总原料/组利用率）
    ws.Cells(r, 1).Value = "一、各组利用率（利用率 = 需求总长 ÷ 原料总长）"
    r = r + 1
    ws.Cells(r, 1).Value = "组名"
    ws.Cells(r, 2).Value = "编号"
    ws.Cells(r, 3).Value = "颜色"
    ws.Cells(r, 4).Value = "支数"
    ws.Cells(r, 5).Value = "总原料"
    ws.Cells(r, 6).Value = "组利用率"
    r = r + 1
    For Each g In root("groups")
        ws.Cells(r, 1).Value = JsonStr(g("name"))
        ws.Cells(r, 2).Value = JsonStr(g("number"))
        ws.Cells(r, 3).Value = JsonStr(g("color"))
        If JsonStr(g("error")) <> "" Then
            ws.Cells(r, 4).Value = "-"
            ws.Cells(r, 5).Value = "-"
            ws.Cells(r, 6).Value = "-"
        Else
            ws.Cells(r, 4).Value = CLng(g("total_bars"))
            ws.Cells(r, 5).Value = CLng(g("material_total"))
            ws.Cells(r, 6).Value = CDbl(g("utilization"))
            ws.Cells(r, 6).NumberFormat = "0.00%"
        End If
        r = r + 1
    Next g

    ' ② 失败组及原因（JSON failed_groups，含分模式提示）
    r = r + 1
    ws.Cells(r, 1).Value = "二、失败组及原因"
    r = r + 1
    ws.Cells(r, 1).Value = "序号"
    ws.Cells(r, 2).Value = "组名"
    ws.Cells(r, 3).Value = "原因"
    r = r + 1
    If Not IsNull(summary("failed_groups")) Then
        For Each f In summary("failed_groups")
            ws.Cells(r, 1).Value = CLng(f("index"))
            ws.Cells(r, 2).Value = JsonStr(f("name"))
            ws.Cells(r, 3).Value = JsonStr(f("reason"))
            r = r + 1
        Next f
    End If
    If CLng(summary("failed")) = 0 Then
        ws.Cells(r, 3).Value = "（无失败组）"
        r = r + 1
    End If

    ' ③ 告警列表（warnings 原文，含断货剔除告警；米重缺失告警已并入）
    r = r + 1
    ws.Cells(r, 1).Value = "三、告警"
    r = r + 1
    i = 0
    Dim a As Variant
    For Each a In alerts
        i = i + 1
        ws.Cells(r, 1).Value = i
        ws.Cells(r, 2).Value = CStr(a)
        r = r + 1
    Next a
    If i = 0 Then
        ws.Cells(r, 2).Value = "（无告警）"
        r = r + 1
    End If

    ' ④ 总利用率（仅计成功组，§3 口径）
    r = r + 1
    ws.Cells(r, 1).Value = "四、总利用率（仅计成功组）"
    ws.Cells(r, 3).Value = CDbl(summary("utilization"))
    ws.Cells(r, 3).NumberFormat = "0.00%"
End Sub
