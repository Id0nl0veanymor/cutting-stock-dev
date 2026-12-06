Attribute VB_Name = "modConfigUI"
'*****************************************************************************
' modConfigUI.bas - 配置中心面板（参数 / 规格库 / 米重表）
'*****************************************************************************
' 面板不是旁挂的说明窗：面板内容就是优化实际读取的数据。
'   - 参数：空白表示"未设置"，优化时用内置默认；
'   - 规格库 / 米重表：列表内增删改，保存后长期有效；
'   - 「保存全局配置」写全局配置表（两份同步），并覆盖当前工作簿已有的同名表；
'   - 「应用到当前工作簿」只写当前工作簿（缺表则新建），不动全局配置。
' 取值优先级：当前工作簿 → 全局配置 → 内置默认（逐表、逐参数独立判断）。
'*****************************************************************************

Option Explicit

Private Const TITLE As String = "配置中心"

Private mSpecs As Collection
Private mWeights As Collection
Private mDirty As Boolean            ' 任一处有未保存修改（关闭提示用）
Private mParamsDirty As Boolean
Private mSpecsDirty As Boolean
Private mWeightsDirty As Boolean
Private mLoading As Boolean
Private mStampPath As String         ' 列表来源文件的路径与修改时间（外部改动检测）
Private mGlobalStamp As Double

' ---------------------------------------------------------------------------
' 打开 / 初始化
' ---------------------------------------------------------------------------
Public Sub ShowConfigCenter()
    On Error Resume Next
    If Not frmConfig.Visible Then frmConfig.Show vbModeless
    On Error GoTo 0
End Sub

Public Function IsVisible() As Boolean
    On Error Resume Next
    IsVisible = frmConfig.Visible
    On Error GoTo 0
End Function

Public Sub InitForm(frm As Object)
    mLoading = True
    mDirty = False
    mParamsDirty = False
    mSpecsDirty = False
    mWeightsDirty = False

    StyleForm frm
    If Not modGlobalConfig.ConfigExists() Then modGlobalConfig.EnsureExists

    ' 模式下拉候选运行时填充（设计期 AddItem 不随 .frx 持久化，2026-11-28 真机反馈候选为空）
    With frm.cboP_Mode
        .Clear
        .AddItem modConfig.MODE_LABEL_SPEC
        .AddItem modConfig.MODE_LABEL_FIXED
        .AddItem modConfig.MODE_LABEL_VARIABLE
    End With

    LoadParams frm
    Set mSpecs = LoadSpecRows()
    Set mWeights = LoadWeightRows()
    FillSpecList frm
    FillWeightList frm
    ClearSpecEditor frm
    ClearWeightEditor frm
    SetTab frm, 0
    RefreshSource frm
    RememberStamp
    frm.lblTip.Caption = "保存后长期有效，直到下次修改；工作簿已有同名表时优先用工作簿的。"

    mLoading = False
End Sub

' 面板重新获得焦点时调用：全局配置表在外部被改过就刷新（未改动的部分）
Public Sub RefreshIfChanged(frm As Object)
    Dim p As String
    Dim st As Double

    If mLoading Then Exit Sub
    If Not modGlobalConfig.ConfigExists() Then Exit Sub

    p = modGlobalConfig.ActivePath()
    st = 0
    On Error Resume Next
    st = FileDateTime(p)
    On Error GoTo 0
    If p = mStampPath And st = mGlobalStamp Then Exit Sub

    mStampPath = p
    mGlobalStamp = st

    mLoading = True
    If Not mParamsDirty Then LoadParams frm
    If Not mSpecsDirty Then
        Set mSpecs = LoadSpecRows()
        FillSpecList frm
    End If
    If Not mWeightsDirty Then
        Set mWeights = LoadWeightRows()
        FillWeightList frm
    End If
    ClearSpecEditor frm
    ClearWeightEditor frm
    RefreshSource frm
    mLoading = False
End Sub

Private Sub RememberStamp()
    mStampPath = modGlobalConfig.ActivePath()
    mGlobalStamp = 0
    If Len(mStampPath) > 0 Then
        On Error Resume Next
        mGlobalStamp = FileDateTime(mStampPath)
        On Error GoTo 0
    End If
End Sub

' 保存后整表重载，保证面板与文件一致
Private Sub ReloadAll(frm As Object)
    mLoading = True
    LoadParams frm
    Set mSpecs = LoadSpecRows()
    Set mWeights = LoadWeightRows()
    FillSpecList frm
    FillWeightList frm
    ClearSpecEditor frm
    ClearWeightEditor frm
    RefreshSource frm
    RememberStamp
    mLoading = False
End Sub

' 参数编辑 → 只标记参数；规格库/米重表的列表编辑另行标记
Public Sub MarkDirty()
    If mLoading Then Exit Sub
    mParamsDirty = True
    mDirty = True
End Sub

Private Sub StyleForm(frm As Object)
    On Error Resume Next
    frm.Font.Name = "微软雅黑"
    frm.Font.Size = 9
    frm.lblTitle.Font.Size = 12
    frm.lblTitle.Font.Bold = True
    frm.lblSource.Font.Size = 8
    frm.lblTip.Font.Size = 8
    frm.btnSaveGlobal.Font.Bold = True
    On Error GoTo 0
End Sub

Public Sub RefreshSource(frm As Object)
    frm.lblSource.Caption = "来源：" & modGlobalConfig.SourceText()
End Sub

Private Sub LoadParams(frm As Object)
    frm.cboP_Mode.value = ModeLabel(NormalizeMode(modGlobalConfig.EffectiveParam( _
                          modConfig.PARAM_MODE, modConfig.MODE_DEFAULT)))
    frm.txtP_Kerf.value = modGlobalConfig.EffectiveParam(modConfig.PARAM_KERF, CStr(modConfig.KERF_DEFAULT))
    frm.txtP_Remnant.value = modGlobalConfig.EffectiveParam(modConfig.PARAM_REMNANT, CStr(modConfig.REMNANT_DEFAULT))
    frm.txtP_Stock.value = modGlobalConfig.EffectiveParam(modConfig.PARAM_STOCK, "6000")
    frm.txtP_Min.value = modGlobalConfig.EffectiveParam(modConfig.PARAM_MIN_LEN, CStr(modConfig.MIN_LEN_DEFAULT))
    frm.txtP_Max.value = modGlobalConfig.EffectiveParam(modConfig.PARAM_MAX_LEN, CStr(modConfig.MAX_LEN_DEFAULT))
    frm.txtP_Step.value = modGlobalConfig.EffectiveParam(modConfig.PARAM_STEP, CStr(modConfig.STEP_DEFAULT))
    frm.txtP_Slots.value = modGlobalConfig.EffectiveParam(modConfig.PARAM_SLOTS, CStr(modConfig.SLOTS_DEFAULT))
End Sub

' 模式存储值 → 中文显示标签
Private Function ModeLabel(ByVal m As String) As String
    Select Case m
        Case modConfig.MODE_FIXED
            ModeLabel = modConfig.MODE_LABEL_FIXED
        Case modConfig.MODE_VARIABLE
            ModeLabel = modConfig.MODE_LABEL_VARIABLE
        Case Else
            ModeLabel = modConfig.MODE_LABEL_SPEC
    End Select
End Function

' 按当前模式下拉值显隐参数项（用户 2026-11-28：步长等进阶参数仅在对应模式出现）：
'   规格选型 → 锯缝/余料阈值；固定 → +来料长度；可变 → 最小长/最大长/步长/槽位数
Public Sub ApplyModeVisibility(frm As Object)
    Dim m As String
    m = NormalizeMode(CStr(frm.cboP_Mode.value))

    frm.lblP_Stock.Visible = (m = modConfig.MODE_FIXED)
    frm.txtP_Stock.Visible = (m = modConfig.MODE_FIXED)
    frm.lblP_Min.Visible = (m = modConfig.MODE_VARIABLE)
    frm.txtP_Min.Visible = (m = modConfig.MODE_VARIABLE)
    frm.lblP_Max.Visible = (m = modConfig.MODE_VARIABLE)
    frm.txtP_Max.Visible = (m = modConfig.MODE_VARIABLE)
    frm.lblP_Step.Visible = (m = modConfig.MODE_VARIABLE)
    frm.txtP_Step.Visible = (m = modConfig.MODE_VARIABLE)
    frm.lblP_Slots.Visible = (m = modConfig.MODE_VARIABLE)
    frm.txtP_Slots.Visible = (m = modConfig.MODE_VARIABLE)
End Sub

' 模式下拉变更（frmConfig 的 cboP_Mode_Change 调用）：标记脏 + 刷新显隐
Public Sub OnModeChange(frm As Object)
    MarkDirty
    ApplyModeVisibility frm
End Sub

' ---------------------------------------------------------------------------
' 页签
' ---------------------------------------------------------------------------
Public Sub SetTab(frm As Object, ByVal idx As Long)
    Dim isP As Boolean
    Dim isS As Boolean
    Dim isW As Boolean

    isP = (idx = 0)
    isS = (idx = 1)
    isW = (idx = 2)

    frm.lblP_Mode.Visible = isP
    frm.cboP_Mode.Visible = isP
    frm.lblP_Kerf.Visible = isP
    frm.txtP_Kerf.Visible = isP
    frm.lblP_Remnant.Visible = isP
    frm.txtP_Remnant.Visible = isP
    frm.lblP_Stock.Visible = isP
    frm.txtP_Stock.Visible = isP
    frm.lblP_Min.Visible = isP
    frm.txtP_Min.Visible = isP
    frm.lblP_Max.Visible = isP
    frm.txtP_Max.Visible = isP
    frm.lblP_Step.Visible = isP
    frm.txtP_Step.Visible = isP
    frm.lblP_Slots.Visible = isP
    frm.txtP_Slots.Visible = isP
    frm.lblPHint.Visible = isP
    If isP Then ApplyModeVisibility frm

    frm.lstSpec.Visible = isS
    frm.lblS_Spec.Visible = isS
    frm.txtS_Spec.Visible = isS
    frm.lblS_StockLen.Visible = isS
    frm.txtS_StockLen.Visible = isS
    frm.lblS_Status.Visible = isS
    frm.txtS_Status.Visible = isS
    frm.lblS_Remark.Visible = isS
    frm.txtS_Remark.Visible = isS
    frm.btnS_Add.Visible = isS
    frm.btnS_Update.Visible = isS
    frm.btnS_Delete.Visible = isS
    frm.lblSHint.Visible = isS

    frm.lstWeight.Visible = isW
    frm.lblW_Spec.Visible = isW
    frm.txtW_Spec.Visible = isW
    frm.lblW_Weight.Visible = isW
    frm.txtW_Weight.Visible = isW
    frm.btnW_Add.Visible = isW
    frm.btnW_Update.Visible = isW
    frm.btnW_Delete.Visible = isW
    frm.lblWHint.Visible = isW

    If isP Then
        frm.fraBody.Caption = "参数（全局默认值）"
    ElseIf isS Then
        frm.fraBody.Caption = "规格库（型材规格 / 来料长度 / 状态）"
    Else
        frm.fraBody.Caption = "米重表（kg/m，用于提料单总重）"
    End If
End Sub

' ---------------------------------------------------------------------------
' 数据装载
' ---------------------------------------------------------------------------
Private Function LoadSpecRows() As Collection
    Dim res As Collection
    Dim rows As Collection
    Dim ws As Worksheet
    Dim r As Long
    Dim lastRow As Long
    Dim i As Long
    Dim v As Variant

    Set res = New Collection
    Set LoadSpecRows = res
    If modGlobalConfig.WorkbookSheetHasData(modConfig.SHEET_SPEC_LIB) Then
        Set ws = TargetWb().Worksheets(modConfig.SHEET_SPEC_LIB)
        lastRow = ws.Cells(ws.rows.Count, 1).End(xlUp).row
        For r = 2 To lastRow
            If Len(Trim$(CStr(ws.Cells(r, 1).value))) > 0 Then
                res.Add Array(Trim$(CStr(ws.Cells(r, 1).value)), _
                              Trim$(CStr(ws.Cells(r, 2).value)), _
                              Trim$(CStr(ws.Cells(r, 3).value)), _
                              Trim$(CStr(ws.Cells(r, 4).value)))
            End If
        Next r
    Else
        Set rows = modGlobalConfig.ReadRows(modConfig.SHEET_SPEC_LIB, 4)
        For i = 1 To rows.Count
            v = rows(i)
            If Len(Trim$(CStr(v(0)))) > 0 Then
                res.Add Array(Trim$(CStr(v(0))), Trim$(CStr(v(1))), _
                              Trim$(CStr(v(2))), Trim$(CStr(v(3))))
            End If
        Next i
    End If
End Function

Private Function LoadWeightRows() As Collection
    Dim res As Collection
    Dim rows As Collection
    Dim ws As Worksheet
    Dim r As Long
    Dim lastRow As Long
    Dim i As Long
    Dim v As Variant

    Set res = New Collection
    Set LoadWeightRows = res
    If modGlobalConfig.WorkbookSheetHasData(modConfig.SHEET_WEIGHT) Then
        Set ws = TargetWb().Worksheets(modConfig.SHEET_WEIGHT)
        lastRow = ws.Cells(ws.rows.Count, 1).End(xlUp).row
        For r = 2 To lastRow
            If Len(Trim$(CStr(ws.Cells(r, 1).value))) > 0 Then
                res.Add Array(Trim$(CStr(ws.Cells(r, 1).value)), _
                              Trim$(CStr(ws.Cells(r, 2).value)))
            End If
        Next r
    Else
        Set rows = modGlobalConfig.ReadRows(modConfig.SHEET_WEIGHT, 2)
        For i = 1 To rows.Count
            v = rows(i)
            If Len(Trim$(CStr(v(0)))) > 0 Then
                res.Add Array(Trim$(CStr(v(0))), Trim$(CStr(v(1))))
            End If
        Next i
    End If
End Function

Private Sub FillSpecList(frm As Object)
    Dim i As Long
    Dim a As Variant

    frm.lstSpec.Clear
    For i = 1 To mSpecs.Count
        a = mSpecs(i)
        frm.lstSpec.AddItem CStr(a(0))
        frm.lstSpec.List(i - 1, 1) = CStr(a(1))
        frm.lstSpec.List(i - 1, 2) = CStr(a(2))
        frm.lstSpec.List(i - 1, 3) = CStr(a(3))
    Next i
End Sub

Private Sub FillWeightList(frm As Object)
    Dim i As Long
    Dim a As Variant

    frm.lstWeight.Clear
    For i = 1 To mWeights.Count
        a = mWeights(i)
        frm.lstWeight.AddItem CStr(a(0))
        frm.lstWeight.List(i - 1, 1) = CStr(a(1))
    Next i
End Sub

' ---------------------------------------------------------------------------
' 规格库编辑
' ---------------------------------------------------------------------------
Public Sub SpecSelect(frm As Object)
    Dim idx As Long
    Dim a As Variant

    idx = frm.lstSpec.ListIndex
    If idx < 0 Or idx >= mSpecs.Count Then Exit Sub
    a = mSpecs(idx + 1)
    frm.txtS_Spec.value = CStr(a(0))
    frm.txtS_StockLen.value = CStr(a(1))
    frm.txtS_Status.value = CStr(a(2))
    frm.txtS_Remark.value = CStr(a(3))
End Sub

Public Sub SpecAdd(frm As Object)
    Dim spec As String
    Dim barLen As String

    spec = Trim$(CStr(frm.txtS_Spec.value))
    If Len(spec) = 0 Then
        MsgBox "请填写型材规格。", vbExclamation, TITLE
        Exit Sub
    End If
    barLen = Trim$(CStr(frm.txtS_StockLen.value))
    ' 唯一键 = 规格 + 来料长度：同一规格允许登记多个来料长度
    If FindSpecLen(spec, barLen) > 0 Then
        MsgBox "「" & spec & "」的来料长度 " & IIf(Len(barLen) = 0, "（空）", barLen) & _
               " 已登记，请选中后修改。", vbExclamation, TITLE
        Exit Sub
    End If
    If Not ValidLen(frm.txtS_StockLen.value) Then Exit Sub

    mSpecs.Add Array(spec, barLen, _
                     Trim$(CStr(frm.txtS_Status.value)), Trim$(CStr(frm.txtS_Remark.value)))
    mDirty = True
    mSpecsDirty = True
    FillSpecList frm
    ClearSpecEditor frm
End Sub

Public Sub SpecUpdate(frm As Object)
    Dim idx As Long
    Dim spec As String
    Dim barLen As String
    Dim keep As Collection
    Dim i As Long

    idx = frm.lstSpec.ListIndex
    If idx < 0 Then
        MsgBox "请先在列表中选择一行。", vbExclamation, TITLE
        Exit Sub
    End If
    spec = Trim$(CStr(frm.txtS_Spec.value))
    If Len(spec) = 0 Then
        MsgBox "请填写型材规格。", vbExclamation, TITLE
        Exit Sub
    End If
    barLen = Trim$(CStr(frm.txtS_StockLen.value))
    If FindSpecLen(spec, barLen, idx + 1) > 0 Then
        MsgBox "已存在「" & spec & " + " & IIf(Len(barLen) = 0, "（空）", barLen) & _
               "」这一行，不能重复。", vbExclamation, TITLE
        Exit Sub
    End If
    If Not ValidLen(frm.txtS_StockLen.value) Then Exit Sub

    Set keep = New Collection
    For i = 1 To mSpecs.Count
        If i = idx + 1 Then
            keep.Add Array(spec, barLen, _
                           Trim$(CStr(frm.txtS_Status.value)), Trim$(CStr(frm.txtS_Remark.value)))
        Else
            keep.Add mSpecs(i)
        End If
    Next i
    Set mSpecs = keep
    mDirty = True
    mSpecsDirty = True
    FillSpecList frm
End Sub

Public Sub SpecDelete(frm As Object)
    Dim idx As Long
    Dim keep As Collection
    Dim i As Long
    Dim spec As String

    idx = frm.lstSpec.ListIndex
    If idx < 0 Then
        MsgBox "请先在列表中选择一行。", vbExclamation, TITLE
        Exit Sub
    End If
    spec = CStr(frm.lstSpec.List(idx, 0))
    If MsgBox("删除规格 """ & spec & """？", vbQuestion + vbYesNo, TITLE) <> vbYes Then Exit Sub

    Set keep = New Collection
    For i = 1 To mSpecs.Count
        If i <> idx + 1 Then keep.Add mSpecs(i)
    Next i
    Set mSpecs = keep
    mDirty = True
    mSpecsDirty = True
    FillSpecList frm
    ClearSpecEditor frm
End Sub

Private Sub ClearSpecEditor(frm As Object)
    frm.txtS_Spec.value = ""
    frm.txtS_StockLen.value = ""
    frm.txtS_Status.value = "在售"
    frm.txtS_Remark.value = ""
    frm.lstSpec.ListIndex = -1
End Sub

' 整规格切换：把选中规格的所有来料长度一起设为 断货/在售（长尾项，2026-12-05）
' 入口：按钮 btnS_ToggleSpec、规格列表右键；右键前需先左键选中一行（VBA ListBox 不提供点击行索引）。
Public Sub SpecToggleAllStatus(frm As Object)
    Dim idx As Long
    Dim spec As String
    Dim cur As String
    Dim target As String
    Dim cnt As Long
    Dim i As Long
    Dim a As Variant
    Dim n As Long

    idx = frm.lstSpec.ListIndex
    If idx < 0 Then
        MsgBox "请先在列表中选择一行规格。", vbExclamation, TITLE
        Exit Sub
    End If

    spec = Trim$(CStr(frm.lstSpec.List(idx, 0)))
    cur = Trim$(CStr(frm.lstSpec.List(idx, 2)))
    If cur = "断货" Then target = "在售" Else target = "断货"

    For i = 1 To mSpecs.Count
        a = mSpecs(i)
        If Trim$(CStr(a(0))) = spec Then cnt = cnt + 1
    Next i
    If cnt = 0 Then Exit Sub

    If MsgBox("将规格 """ & spec & """ 的 " & cnt & " 个长度统一设为「" & target & "」？", _
              vbQuestion + vbYesNo, TITLE) <> vbYes Then Exit Sub

    n = BulkSetSpecStatus(spec, target)
    mDirty = True
    mSpecsDirty = True
    FillSpecList frm
    SelectSpecRow frm, spec
    frm.lblTip.Caption = "已将规格 """ & spec & """ 的 " & n & " 行设为「" & target & "」；记得保存全局配置。"
End Sub

' 批量改状态，返回受影响行数
Private Function BulkSetSpecStatus(ByVal spec As String, ByVal target As String) As Long
    Dim keep As Collection
    Dim i As Long
    Dim a As Variant
    Dim n As Long

    Set keep = New Collection
    For i = 1 To mSpecs.Count
        a = mSpecs(i)
        If Trim$(CStr(a(0))) = spec Then
            keep.Add Array(a(0), a(1), target, a(3))
            n = n + 1
        Else
            keep.Add a
        End If
    Next i
    Set mSpecs = keep
    BulkSetSpecStatus = n
End Function

Private Sub SelectSpecRow(frm As Object, ByVal spec As String)
    Dim i As Long
    For i = 0 To frm.lstSpec.ListCount - 1
        If Trim$(CStr(frm.lstSpec.List(i, 0))) = spec Then
            frm.lstSpec.ListIndex = i
            Exit Sub
        End If
    Next i
End Sub

' ---------------------------------------------------------------------------
' 测试专用：整规格切换逻辑（不依赖表单，使用当前 TargetWb 的规格库）
' ---------------------------------------------------------------------------
Public Function TestBulkSetSpec(ByVal spec As String, ByVal target As String, _
                                Optional ByVal reload As Boolean = True) As String
    Dim n As Long

    If reload Or mSpecs Is Nothing Then Set mSpecs = LoadSpecRows()
    n = BulkSetSpecStatus(spec, target)
    TestBulkSetSpec = CStr(n) & "|" & StatusString(spec) & "|" & StatusString("OTHER")
End Function

Private Function StatusString(ByVal spec As String) As String
    Dim i As Long
    Dim a As Variant
    Dim s As String

    For i = 1 To mSpecs.Count
        a = mSpecs(i)
        If Trim$(CStr(a(0))) = spec Then
            If Len(s) > 0 Then s = s & "|"
            s = s & Trim$(CStr(a(2)))
        End If
    Next i
    StatusString = s
End Function

' 唯一键 = 规格 + 来料长度；skipRow 用于「修改」时排除自身
Private Function FindSpecLen(ByVal spec As String, ByVal barLen As Variant, _
                             Optional ByVal skipRow As Long = 0) As Long
    Dim i As Long
    Dim a As Variant

    FindSpecLen = 0
    For i = 1 To mSpecs.Count
        If i <> skipRow Then
            a = mSpecs(i)
            If StrComp(CStr(a(0)), spec, vbTextCompare) = 0 Then
                If SameLen(a(1), barLen) Then
                    FindSpecLen = i
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

' 来料长度比较：都像数字就按数值比（6000 / "6000" / 6000.0 视为同一行）
Private Function SameLen(ByVal a As Variant, ByVal b As Variant) As Boolean
    Dim sa As String
    Dim sb As String

    sa = Trim$(CStr(a))
    sb = Trim$(CStr(b))
    If IsNumeric(sa) And IsNumeric(sb) Then
        SameLen = (Val(sa) = Val(sb))
    Else
        SameLen = (StrComp(sa, sb, vbTextCompare) = 0)
    End If
End Function

' ---------------------------------------------------------------------------
' 米重表编辑
' ---------------------------------------------------------------------------
Public Sub WeightSelect(frm As Object)
    Dim idx As Long
    Dim a As Variant

    idx = frm.lstWeight.ListIndex
    If idx < 0 Or idx >= mWeights.Count Then Exit Sub
    a = mWeights(idx + 1)
    frm.txtW_Spec.value = CStr(a(0))
    frm.txtW_Weight.value = CStr(a(1))
End Sub

Public Sub WeightAdd(frm As Object)
    Dim spec As String

    spec = Trim$(CStr(frm.txtW_Spec.value))
    If Len(spec) = 0 Then
        MsgBox "请填写型材规格。", vbExclamation, TITLE
        Exit Sub
    End If
    If FindWeight(spec) > 0 Then
        MsgBox "规格 """ & spec & """ 已存在，请选中后修改。", vbExclamation, TITLE
        Exit Sub
    End If
    If Not ValidWeight(frm.txtW_Weight.value) Then Exit Sub

    mWeights.Add Array(spec, Trim$(CStr(frm.txtW_Weight.value)))
    mDirty = True
    mWeightsDirty = True
    FillWeightList frm
    ClearWeightEditor frm
End Sub

Public Sub WeightUpdate(frm As Object)
    Dim idx As Long
    Dim spec As String
    Dim keep As Collection
    Dim i As Long

    idx = frm.lstWeight.ListIndex
    If idx < 0 Then
        MsgBox "请先在列表中选择一行。", vbExclamation, TITLE
        Exit Sub
    End If
    spec = Trim$(CStr(frm.txtW_Spec.value))
    If Len(spec) = 0 Then
        MsgBox "请填写型材规格。", vbExclamation, TITLE
        Exit Sub
    End If
    If Not ValidWeight(frm.txtW_Weight.value) Then Exit Sub

    Set keep = New Collection
    For i = 1 To mWeights.Count
        If i = idx + 1 Then
            keep.Add Array(spec, Trim$(CStr(frm.txtW_Weight.value)))
        Else
            keep.Add mWeights(i)
        End If
    Next i
    Set mWeights = keep
    mDirty = True
    mWeightsDirty = True
    FillWeightList frm
End Sub

Public Sub WeightDelete(frm As Object)
    Dim idx As Long
    Dim keep As Collection
    Dim i As Long
    Dim spec As String

    idx = frm.lstWeight.ListIndex
    If idx < 0 Then
        MsgBox "请先在列表中选择一行。", vbExclamation, TITLE
        Exit Sub
    End If
    spec = CStr(frm.lstWeight.List(idx, 0))
    If MsgBox("删除米重 """ & spec & """？", vbQuestion + vbYesNo, TITLE) <> vbYes Then Exit Sub

    Set keep = New Collection
    For i = 1 To mWeights.Count
        If i <> idx + 1 Then keep.Add mWeights(i)
    Next i
    Set mWeights = keep
    mDirty = True
    mWeightsDirty = True
    FillWeightList frm
    ClearWeightEditor frm
End Sub

Private Sub ClearWeightEditor(frm As Object)
    frm.txtW_Spec.value = ""
    frm.txtW_Weight.value = ""
    frm.lstWeight.ListIndex = -1
End Sub

Private Function FindWeight(ByVal spec As String) As Long
    Dim i As Long
    Dim a As Variant

    FindWeight = 0
    For i = 1 To mWeights.Count
        a = mWeights(i)
        If StrComp(CStr(a(0)), spec, vbTextCompare) = 0 Then
            FindWeight = i
            Exit Function
        End If
    Next i
End Function

' ---------------------------------------------------------------------------
' 保存 / 应用 / 打开文件
' ---------------------------------------------------------------------------
Public Sub SaveGlobal(frm As Object)
    Dim params As Object
    Dim specs As Collection
    Dim weights As Collection
    Dim msg As String
    Dim info As String

    ' 外部（如「打开配置表」后直接编辑保存）改过就先载入最新，避免用旧快照覆盖
    RefreshIfChanged frm
    Set params = CollectParams(frm)
    If params Is Nothing Then Exit Sub
    ' 只回写面板里确实改过的列表；没改过的表保持文件原样，不清空
    If mSpecsDirty Then Set specs = mSpecs
    If mWeightsDirty Then Set weights = mWeights

    msg = modGlobalConfig.SaveAll(params, specs, weights)
    If Len(msg) > 0 Then
        MsgBox msg, vbExclamation, TITLE
        Exit Sub
    End If

    ' 工作簿已有同名表时同步覆盖，保证修改立即参与优化
    msg = modGlobalConfig.ApplyToWorkbook(params, specs, weights, True)
    mDirty = False
    mParamsDirty = False
    mSpecsDirty = False
    mWeightsDirty = False
    info = modGlobalConfig.gLastApplyInfo
    ReloadAll frm

    If Len(msg) > 0 Then
        MsgBox "已保存到全局配置表，但同步工作簿失败：" & vbCrLf & msg, vbExclamation, TITLE
        Exit Sub
    End If
    If Len(Trim$(info)) > 0 Then
        MsgBox "已保存到全局配置表（两份已同步）。" & vbCrLf & _
               "当前工作簿同步更新：" & Trim$(info), vbInformation, TITLE
    Else
        MsgBox "已保存到全局配置表（两份已同步）。" & vbCrLf & _
               "当前工作簿没有同名配置表，优化时直接读取全局配置。", vbInformation, TITLE
    End If
End Sub

Public Sub ApplyToWorkbook(frm As Object)
    Dim params As Object
    Dim msg As String
    Dim info As String

    RefreshIfChanged frm
    Set params = CollectParams(frm)
    If params Is Nothing Then Exit Sub

    msg = modGlobalConfig.ApplyToWorkbook(params, mSpecs, mWeights, False)
    If Len(msg) > 0 Then
        MsgBox msg, vbExclamation, TITLE
        Exit Sub
    End If

    info = modGlobalConfig.gLastApplyInfo
    mDirty = False
    mParamsDirty = False
    mSpecsDirty = False
    mWeightsDirty = False
    ReloadAll frm
    MsgBox "已写入当前工作簿：" & Trim$(info) & vbCrLf & _
           "（全局配置未改动）", vbInformation, TITLE
End Sub

Public Sub OpenConfigFile()
    Dim p As String

    If Not modGlobalConfig.ConfigExists() Then modGlobalConfig.EnsureExists
    p = modGlobalConfig.ActivePath()
    If Len(p) = 0 Then
        MsgBox "尚未创建全局配置表，无法打开。", vbExclamation, TITLE
        Exit Sub
    End If
    On Error Resume Next
    Workbooks.Open p
    If Err.Number <> 0 Then
        MsgBox "打开全局配置表失败：" & vbCrLf & Err.Description, vbExclamation, TITLE
    End If
    On Error GoTo 0
End Sub

' ---------------------------------------------------------------------------
' 关闭
' ---------------------------------------------------------------------------
Public Sub QueryClose(frm As Object, ByRef Cancel As Integer, ByVal CloseMode As Integer)
    If Not mDirty Then Exit Sub
    Cancel = 1
    CloseForm frm
End Sub

Public Sub CloseForm(frm As Object)
    Dim r As Long

    If mDirty Then
        r = MsgBox("配置有未保存的修改。" & vbCrLf & vbCrLf & _
                   "是：保存到全局配置" & vbCrLf & _
                   "否：放弃修改" & vbCrLf & _
                   "取消：返回面板", vbQuestion + vbYesNoCancel, TITLE)
        If r = vbCancel Then Exit Sub
        If r = vbYes Then
            SaveGlobal frm
            If mDirty Then Exit Sub
        Else
            DiscardEdits        ' 否：放弃修改，清脏标记后 Unload 才不会被再次拦截
        End If
    End If
    Unload frm
End Sub

' 放弃全部未保存修改（清脏标记；自动化测试亦可调用）
Public Sub DiscardEdits()
    mDirty = False
    mParamsDirty = False
    mSpecsDirty = False
    mWeightsDirty = False
End Sub

' ---------------------------------------------------------------------------
' 参数收集与校验（空白 = 未设置，允许留空）
' ---------------------------------------------------------------------------
Private Function CollectParams(frm As Object) As Object
    Dim d As Object
    Dim s As String

    Set CollectParams = Nothing
    Set d = CreateObject("Scripting.Dictionary")

    d(modConfig.PARAM_MODE) = NormalizeMode(CStr(frm.cboP_Mode.value))

    s = Trim$(CStr(frm.txtP_Kerf.value))
    If Len(s) > 0 Then
        If Not IsNumeric(s) Or Val(s) < 0 Then
            MsgBox "锯缝必须是非负数字（mm），留空表示用内置默认。", vbExclamation, TITLE
            Exit Function
        End If
    End If
    d(modConfig.PARAM_KERF) = s

    s = Trim$(CStr(frm.txtP_Remnant.value))
    If Len(s) > 0 Then
        If Not IsNumeric(s) Or Val(s) < 0 Then
            MsgBox "余料阈值必须是非负数字（mm），留空表示用内置默认。", vbExclamation, TITLE
            Exit Function
        End If
    End If
    d(modConfig.PARAM_REMNANT) = s

    s = Trim$(CStr(frm.txtP_Stock.value))
    d(modConfig.PARAM_STOCK) = s

    s = Trim$(CStr(frm.txtP_Min.value))
    If Len(s) > 0 Then
        If Not IsNumeric(s) Or Val(s) <= 0 Then
            MsgBox "最小长必须是正数，留空表示用内置默认。", vbExclamation, TITLE
            Exit Function
        End If
    End If
    d(modConfig.PARAM_MIN_LEN) = s

    s = Trim$(CStr(frm.txtP_Max.value))
    If Len(s) > 0 Then
        If Not IsNumeric(s) Or Val(s) <= 0 Then
            MsgBox "最大长必须是正数，留空表示用内置默认。", vbExclamation, TITLE
            Exit Function
        End If
    End If
    d(modConfig.PARAM_MAX_LEN) = s

    s = Trim$(CStr(frm.txtP_Step.value))
    If Len(s) > 0 Then
        If Not IsNumeric(s) Or Val(s) <= 0 Then
            MsgBox "步长必须是正数，留空表示用内置默认。", vbExclamation, TITLE
            Exit Function
        End If
    End If
    d(modConfig.PARAM_STEP) = s

    s = Trim$(CStr(frm.txtP_Slots.value))
    If Len(s) > 0 Then
        If Not IsNumeric(s) Or Val(s) < 1 Or Val(s) > 4 Then
            MsgBox "槽位数必须是 1~4 的整数，留空表示用内置默认。", vbExclamation, TITLE
            Exit Function
        End If
    End If
    d(modConfig.PARAM_SLOTS) = s

    Set CollectParams = d
End Function

Private Function ValidLen(ByVal v As Variant) As Boolean
    Dim s As String

    s = Trim$(CStr(v))
    ValidLen = True
    If Len(s) = 0 Then Exit Function
    If IsNumeric(s) Then
        If Val(s) > 0 Then Exit Function
    End If
    ValidLen = False
    MsgBox "来料长度必须是正数（mm），可留空。", vbExclamation, TITLE
End Function

Private Function ValidWeight(ByVal v As Variant) As Boolean
    Dim s As String

    s = Trim$(CStr(v))
    ValidWeight = False
    If Len(s) = 0 Then
        MsgBox "请填写米重（kg/m）。", vbExclamation, TITLE
        Exit Function
    End If
    If Not IsNumeric(s) Then
        MsgBox "米重必须是数字（kg/m）。", vbExclamation, TITLE
        Exit Function
    End If
    If Val(s) <= 0 Then
        MsgBox "米重必须大于 0。", vbExclamation, TITLE
        Exit Function
    End If
    ValidWeight = True
End Function

Private Function NormalizeMode(ByVal m As String) As String
    Dim s As String
    s = LCase$(Replace(Replace(Trim$(m), " ", ""), ChrW$(&H3000), ""))
    Select Case s
        Case modConfig.MODE_FIXED, "fixed", modConfig.MODE_LABEL_FIXED, "固定来料"
            NormalizeMode = modConfig.MODE_FIXED
        Case modConfig.MODE_VARIABLE, "variable", modConfig.MODE_LABEL_VARIABLE, "可变步长"
            NormalizeMode = modConfig.MODE_VARIABLE
        Case modConfig.MODE_SPEC, "spec", modConfig.MODE_LABEL_SPEC
            NormalizeMode = modConfig.MODE_SPEC
        Case Else
            NormalizeMode = modConfig.MODE_DEFAULT
    End Select
End Function

' ---------------------------------------------------------------------------
' 自动化测试入口
' ---------------------------------------------------------------------------
Public Function TestLoadParams() As String
    modData.LoadRunParams
    TestLoadParams = modRunner.gMode & "|" & CStr(modRunner.gKerf) & "|" & _
                     CStr(modRunner.gRemnant) & "|" & modRunner.gStockList
End Function

' 关闭面板（自动化测试用，不弹未保存提示）
Public Sub TestHide()
    On Error Resume Next
    frmConfig.Hide
    On Error GoTo 0
End Sub

' 自动化测试回归：放弃修改必须同时清除所有分类脏标记。
' 不在 COM 自动化中 Unload 无模式窗体；真实关闭由人工验证。
Public Function TestDiscardEdits() As Boolean
    mDirty = True
    mParamsDirty = True
    mSpecsDirty = True
    mWeightsDirty = True

    DiscardEdits

    TestDiscardEdits = Not (mDirty Or mParamsDirty Or mSpecsDirty Or mWeightsDirty)
End Function

' 自动化测试：模式下拉候选（返回「数量|项1|项2|...」），验证运行时填充生效。
' 只 New 不 Show，不用 Unload（COM 自动化中 Unload 无模式窗体会挂起），靠引用释放。
Public Function TestModeComboInfo() As String
    Dim f As Object
    Dim i As Long

    On Error GoTo fail
    Set f = New frmConfig
    TestModeComboInfo = CStr(f.cboP_Mode.ListCount)
    For i = 0 To f.cboP_Mode.ListCount - 1
        TestModeComboInfo = TestModeComboInfo & "|" & f.cboP_Mode.List(i)
    Next i
    Set f = Nothing
    Exit Function
fail:
    TestModeComboInfo = "ERR"
End Function
