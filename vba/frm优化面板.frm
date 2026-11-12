VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E72-00AA005BEDCF} frm优化面板
   Caption         =   "切割优化面板"
   ClientHeight    =   8500
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   12700
   ShowModal       =   0
End
Attribute VB_Name = "frm优化面板"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'*****************************************************************************
' frm优化面板 —— 参考原 Delphi 主窗体 / 原插件交互形态的参数+进度面板
'*****************************************************************************
' 控件全部在 UserForm_Initialize 中程序化创建（导入本 .frm 不需要 .frx）。
' 用法：选模式 → 填参数 → 「开始优化」；计算中进度条实时刷新（200ms 节奏），
'       「停止计算」= taskkill 强杀（停止即弃，对齐原程序 @0x471F34）。
' 参数在每次「开始优化」时写回「参数」sheet 记忆，下次打开自动带出。
'*****************************************************************************

Private WithEvents cboMode As MSForms.ComboBox
Private WithEvents btnStart As MSForms.CommandButton
Private WithEvents btnStop As MSForms.CommandButton

Private txtKerf As MSForms.TextBox
Private txtRemnant As MSForms.TextBox
Private txtStock As MSForms.TextBox
Private txtMin As MSForms.TextBox
Private txtMax As MSForms.TextBox
Private txtStep As MSForms.TextBox
Private txtSlots As MSForms.TextBox
Private txtProjName As MSForms.TextBox
Private txtProjNo As MSForms.TextBox

Private lblFixedRow As MSForms.Label
Private lblVarRow As MSForms.Label
Private lblSpecNote As MSForms.Label
Private lblBarBack As MSForms.Label
Private lblBarFill As MSForms.Label
Private lblPercent As MSForms.Label
Private lblStatus As MSForms.Label

Private mBarWidth As Double
Private mRunning As Boolean

' ---------------------------------------------------------------------------
' 界面构建
' ---------------------------------------------------------------------------

Private Sub UserForm_Initialize()
    BuildControls
    LoadParamsToControls
    ToggleModeRows
End Sub

Private Sub BuildControls()
    Dim lbl As MSForms.Label

    ' 窗体尺寸（运行期设置，覆盖 .frm 头部数值，单位=磅）
    Me.Width = 520
    Me.Height = 240

    ' 第 1 行：模式 / 锯缝 / 余料阈值
    AddLabel "lblMode", 16, 12, 44, 16, "模式："
    Set cboMode = AddCombo("cboMode", 62, 8, 110, 20)
    cboMode.AddItem modConfig.MODE_SPEC
    cboMode.AddItem modConfig.MODE_FIXED
    cboMode.AddItem modConfig.MODE_VARIABLE
    AddLabel "lblKerf", 186, 12, 76, 16, "锯缝(mm)："
    Set txtKerf = AddText("txtKerf", 264, 8, 48, 20)
    AddLabel "lblRem", 320, 12, 96, 16, "余料阈值(mm)："
    Set txtRemnant = AddText("txtRemnant", 418, 8, 60, 20)

    ' 第 2 行：项目信息
    AddLabel "lblPn", 16, 40, 66, 16, "项目名称："
    Set txtProjName = AddText("txtProjName", 84, 36, 160, 20)
    AddLabel "lblPno", 268, 40, 66, 16, "项目编号："
    Set txtProjNo = AddText("txtProjNo", 336, 36, 142, 20)

    ' 第 3 行：fixed 模式专属（来料长度）
    Set lblFixedRow = AddLabel("lblFixed", 16, 68, 190, 16, "来料长度(空格分隔，≤4 种)：")
    Set txtStock = AddText("txtStock", 208, 64, 270, 20)

    ' 第 3 行：variable 模式专属（长度区间）
    Set lblVarRow = AddLabel("lblVarMin", 16, 68, 52, 16, "最小长：")
    Set txtMin = AddText("txtMin", 70, 64, 52, 20)
    Set lblVarRow = AddLabel("lblVarMax", 134, 68, 52, 16, "最大长：")
    Set txtMax = AddText("txtMax", 188, 64, 52, 20)
    Set lblVarRow = AddLabel("lblVarStep", 252, 68, 46, 16, "步长：")
    Set txtStep = AddText("txtStep", 300, 64, 52, 20)
    Set lblVarRow = AddLabel("lblVarSlots", 364, 68, 52, 16, "槽位数：")
    Set txtSlots = AddText("txtSlots", 418, 64, 40, 20)

    ' 第 3 行：spec 模式说明
    Set lblSpecNote = AddLabel("lblSpecNote", 16, 68, 440, 16, _
        "spec 模式：按「规格库」sheet 选料，断货自动剔除，可用行级「来料规格」覆盖。")

    ' 进度条（双层 Label 模拟，无 OCX 依赖）
    Set lblBarBack = AddLabel("lblBarBack", 16, 96, 450, 16, "")
    lblBarBack.BackStyle = fmBackStyleOpaque
    lblBarBack.BackColor = RGB(232, 232, 232)
    lblBarBack.BorderStyle = fmBorderStyleSingle
    Set lblBarFill = AddLabel("lblBarFill", 18, 98, 0, 12, "")
    lblBarFill.BackStyle = fmBackStyleOpaque
    lblBarFill.BackColor = RGB(0, 153, 68)
    lblBarFill.BorderStyle = fmBorderStyleNone
    mBarWidth = 446
    Set lblPercent = AddLabel("lblPercent", 16, 116, 90, 14, "0.0%")
    Set lblStatus = AddLabel("lblStatus", 110, 116, 356, 14, "就绪。")

    ' 按钮
    Set btnStart = AddButton("btnStart", 170, 144, 110, 30, "开始优化")
    Set btnStop = AddButton("btnStop", 300, 144, 110, 30, "停止计算")
    btnStop.Enabled = False
End Sub

Private Function AddLabel(ByVal nm As String, ByVal x As Double, ByVal y As Double, _
                          ByVal w As Double, ByVal h As Double, ByVal cap As String) As MSForms.Label
    Dim c As MSForms.Control
    Set c = Me.Controls.Add("Forms.Label.1", nm)
    c.Left = x: c.Top = y: c.Width = w: c.Height = h
    c.Caption = cap
    Set AddLabel = c
End Function

Private Function AddText(ByVal nm As String, ByVal x As Double, ByVal y As Double, _
                         ByVal w As Double, ByVal h As Double) As MSForms.TextBox
    Dim c As MSForms.Control
    Set c = Me.Controls.Add("Forms.TextBox.1", nm)
    c.Left = x: c.Top = y: c.Width = w: c.Height = h
    Set AddText = c
End Function

Private Function AddCombo(ByVal nm As String, ByVal x As Double, ByVal y As Double, _
                          ByVal w As Double, ByVal h As Double) As MSForms.ComboBox
    Dim c As MSForms.Control
    Set c = Me.Controls.Add("Forms.ComboBox.1", nm)
    c.Left = x: c.Top = y: c.Width = w: c.Height = h
    c.Style = fmStyleDropDownList          ' 只允许下拉选择，杜绝非法值
    Set AddCombo = c
End Function

Private Function AddButton(ByVal nm As String, ByVal x As Double, ByVal y As Double, _
                           ByVal w As Double, ByVal h As Double, ByVal cap As String) As MSForms.CommandButton
    Dim c As MSForms.Control
    Set c = Me.Controls.Add("Forms.CommandButton.1", nm)
    c.Left = x: c.Top = y: c.Width = w: c.Height = h
    c.Caption = cap
    Set AddButton = c
End Function

' ---------------------------------------------------------------------------
' 参数装载 / 模式切换 / 持久化
' ---------------------------------------------------------------------------

Private Sub LoadParamsToControls()
    ' 从「参数」sheet（含默认值）读入 modRunner 全局，再填到控件
    modData.LoadRunParams
    cboMode.Value = modRunner.gMode
    txtKerf.Text = CStr(modRunner.gKerf)
    txtRemnant.Text = CStr(modRunner.gRemnant)
    txtStock.Text = modRunner.gStockList
    txtMin.Text = CStr(modRunner.gMinLen)
    txtMax.Text = CStr(modRunner.gMaxLen)
    txtStep.Text = CStr(modRunner.gStepLen)
    txtSlots.Text = CStr(modRunner.gSlots)
    txtProjName.Text = modData.gProjectName
    txtProjNo.Text = modData.gProjectNo
End Sub

Private Sub ToggleModeRows()
    Dim isFixed As Boolean, isVar As Boolean, isSpec As Boolean
    isSpec = (cboMode.Value = modConfig.MODE_SPEC)
    isFixed = (cboMode.Value = modConfig.MODE_FIXED)
    isVar = (cboMode.Value = modConfig.MODE_VARIABLE)

    lblFixedRow.Visible = isFixed
    txtStock.Visible = isFixed
    lblSpecNote.Visible = isSpec
    txtMin.Visible = isVar
    txtMax.Visible = isVar
    txtStep.Visible = isVar
    txtSlots.Visible = isVar
    Me.Controls("lblVarMin").Visible = isVar
    Me.Controls("lblVarMax").Visible = isVar
    Me.Controls("lblVarStep").Visible = isVar
    Me.Controls("lblVarSlots").Visible = isVar
End Sub

Private Sub cboMode_Change()
    ToggleModeRows
End Sub

' 收集并校验控件参数 → 写入 modRunner/modData 全局。合法返回 True。
Private Function CollectParams() As Boolean
    CollectParams = False

    If Not IsNumeric(txtKerf.Text) Or Val(txtKerf.Text) < 0 Then
        MsgWarn "锯缝须为 ≥0 的数字。": txtKerf.SetFocus: Exit Function
    End If
    If Not IsNumeric(txtRemnant.Text) Or Val(txtRemnant.Text) < 0 Then
        MsgWarn "余料阈值须为 ≥0 的数字。": txtRemnant.SetFocus: Exit Function
    End If

    Dim stock As String
    stock = Trim$(Replace(Replace(Replace(txtStock.Text, ",", " "), "，", " "), "、", " "))
    If cboMode.Value = modConfig.MODE_FIXED Then
        If Len(stock) = 0 Then
            MsgWarn "fixed 模式必须填写来料长度（空格分隔，≤4 种）。": txtStock.SetFocus: Exit Function
        End If
        Dim toks As Variant, i As Long
        toks = Split(stock, " ")
        For i = LBound(toks) To UBound(toks)
            If Len(Trim$(toks(i))) > 0 Then
                If Not IsNumeric(toks(i)) Or Val(toks(i)) <= 0 Then
                    MsgWarn "来料长度含非法值：「" & toks(i) & "」。": txtStock.SetFocus: Exit Function
                End If
            End If
        Next i
    ElseIf cboMode.Value = modConfig.MODE_VARIABLE Then
        If Not IsNumeric(txtMin.Text) Or Not IsNumeric(txtMax.Text) _
           Or Not IsNumeric(txtStep.Text) Or Not IsNumeric(txtSlots.Text) Then
            MsgWarn "可变模式的 最小长/最大长/步长/槽位数 须全为数字。": Exit Function
        End If
        If Val(txtMin.Text) <= 0 Or Val(txtMax.Text) <= Val(txtMin.Text) Then
            MsgWarn "最大长必须大于最小长。": txtMax.SetFocus: Exit Function
        End If
        If Val(txtStep.Text) <= 0 Then
            MsgWarn "步长须为正数。": txtStep.SetFocus: Exit Function
        End If
        If Val(txtSlots.Text) < 1 Then
            MsgWarn "槽位数须 ≥1。": txtSlots.SetFocus: Exit Function
        End If
    End If

    modRunner.gMode = cboMode.Value
    modRunner.gKerf = CLng(Val(txtKerf.Text))
    modRunner.gRemnant = CLng(Val(txtRemnant.Text))
    modRunner.gStockList = stock
    modRunner.gMinLen = CLng(Val(txtMin.Text))
    modRunner.gMaxLen = CLng(Val(txtMax.Text))
    modRunner.gStepLen = CLng(Val(txtStep.Text))
    modRunner.gSlots = CLng(Val(txtSlots.Text))
    modData.gProjectName = Trim$(txtProjName.Text)
    modData.gProjectNo = Trim$(txtProjNo.Text)
    CollectParams = True
End Function

' 参数写回「参数」sheet（记忆上次设置；缺 sheet 则创建）
Private Sub PersistParams()
    On Error GoTo done
    Dim ws As Worksheet
    Set ws = Nothing
    Dim sh As Worksheet
    For Each sh In ThisWorkbook.Sheets
        If sh.Name = modConfig.SHEET_PARAMS Then Set ws = sh
    Next sh
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add
        ws.Name = modConfig.SHEET_PARAMS
    End If
    ws.Cells(1, 1).Value = modConfig.PARAM_MODE:          ws.Cells(1, 2).Value = modRunner.gMode
    ws.Cells(2, 1).Value = modConfig.PARAM_KERF:          ws.Cells(2, 2).Value = modRunner.gKerf
    ws.Cells(3, 1).Value = modConfig.PARAM_REMNANT:       ws.Cells(3, 2).Value = modRunner.gRemnant
    ws.Cells(4, 1).Value = modConfig.PARAM_STOCK:         ws.Cells(4, 2).Value = modRunner.gStockList
    ws.Cells(5, 1).Value = modConfig.PARAM_MIN_LEN:       ws.Cells(5, 2).Value = modRunner.gMinLen
    ws.Cells(6, 1).Value = modConfig.PARAM_MAX_LEN:       ws.Cells(6, 2).Value = modRunner.gMaxLen
    ws.Cells(7, 1).Value = modConfig.PARAM_STEP:          ws.Cells(7, 2).Value = modRunner.gStepLen
    ws.Cells(8, 1).Value = modConfig.PARAM_SLOTS:         ws.Cells(8, 2).Value = modRunner.gSlots
    ws.Cells(9, 1).Value = modConfig.PARAM_PROJECT_NAME:  ws.Cells(9, 2).Value = modData.gProjectName
    ws.Cells(10, 1).Value = modConfig.PARAM_PROJECT_NO:   ws.Cells(10, 2).Value = modData.gProjectNo
done:
    On Error GoTo 0
End Sub

Private Sub MsgWarn(ByVal s As String)
    MsgBox s, vbExclamation, modConfig.APP_TITLE
End Sub

' ---------------------------------------------------------------------------
' 开始优化：取数 → 启动 exe → 面板进度条轮询 → 写回
' ---------------------------------------------------------------------------

Private Sub btnStart_Click()
    Dim inputPath As String
    Dim rc As Long

    If mRunning Then
        MsgWarn "已有计算在进行，请等待完成或先点「停止计算」。"
        Exit Sub
    End If
    If modRunner.gPid > 0 Then
        MsgWarn "求解进程尚在运行（可能由「一键优化」启动），请先停止或等待完成。"
        Exit Sub
    End If
    If Not CollectParams() Then Exit Sub

    PersistParams                          ' 记忆本次参数
    SetRunning True
    ResetProgress "取数中…"

    On Error GoTo fail
    inputPath = modData.ExportInput(modConfig.TempDir())
    If Len(inputPath) = 0 Then GoTo finishUp

    ResetProgress "启动求解程序…"
    If Not modRunner.RunOptimize(inputPath, modConfig.TempResultPath(), _
                                 modConfig.TempProgressPath()) Then GoTo finishUp

    ' 轮询循环：WaitStep 单步 + 面板进度条刷新（等价 ProcessMessages）
    Dim t0 As Single, el As Single
    t0 = Timer
    Do
        rc = modRunner.WaitStep()
        UpdateProgressDisplay
        DoEvents
        If rc >= 0 Then Exit Do
        el = Timer - t0
        If el < 0 Then el = el + 86400!
        If el > CSng(modConfig.RUN_TIMEOUT_SEC) Then
            rc = 3
            Exit Do
        End If
    Loop

    ShowResult rc
    GoTo finishUp

fail:
    Dim d As String
    d = Err.Description
    MsgBox "运行出错：" & d, vbExclamation, modConfig.APP_TITLE

finishUp:
    SetRunning False
    On Error GoTo 0
End Sub

Private Sub ShowResult(ByVal rc As Long)
    Dim msg As String
    Select Case rc
        Case 0
            If Not modRunner.LoadResultJson() Then
                MsgWarn "求解成功但未找到结果 JSON 文件：" & modConfig.TempResultPath()
                Exit Sub
            End If
            Dim errDesc As String
            errDesc = modData.WriteBack(modRunner.gResultJson)
            If Len(errDesc) > 0 Then
                MsgWarn "结果写回失败：" & errDesc
            Else
                msg = "优化完成。" & ResultDigest() & vbCrLf & _
                      "结果已写入：优化方案 / 提料单 / 汇总与告警"
                MsgBox msg, vbInformation, modConfig.APP_TITLE
            End If
        Case 1
            msg = "计算已取消，本次结果不写回（对齐原程序：停止即弃）。"
            If Len(modRunner.gDoneMessage) > 0 Then msg = msg & vbCrLf & modRunner.gDoneMessage
            MsgBox msg, vbInformation, modConfig.APP_TITLE
        Case 2
            MsgWarn "求解失败：" & modRunner.gDoneMessage
        Case 3
            MsgWarn "计算超时（超过 " & CStr(modConfig.RUN_TIMEOUT_SEC) & " 秒），未写回。" & _
                    "可点「停止计算」终止进程。"
    End Select
End Sub

' 结果摘要（总组数/失败数/总利用率），解析失败不影响主流程
Private Function ResultDigest() As String
    On Error Resume Next
    Dim root As Object
    Set root = JsonConverter.ParseJson(modRunner.gResultJson)
    If root Is Nothing Then Exit Function
    ResultDigest = vbCrLf & "  组数 " & CStr(CLng(root("summary")("total"))) & _
                   "（成功 " & CStr(CLng(root("summary")("total")) - CLng(root("summary")("failed"))) & _
                   " / 失败 " & CStr(CLng(root("summary")("failed"))) & "）  总利用率 " & _
                   Format$(CDbl(root("summary")("utilization")), "0.0%")
    On Error GoTo 0
End Function

' ---------------------------------------------------------------------------
' 停止 / 进度显示
' ---------------------------------------------------------------------------

Private Sub btnStop_Click()
    modRunner.StopOptimize
    lblStatus.Caption = "正在终止求解进程…"
End Sub

Private Sub ResetProgress(ByVal status As String)
    lblBarFill.Width = 0
    lblPercent.Caption = "0.0%"
    lblStatus.Caption = status
End Sub

Private Sub UpdateProgressDisplay()
    If Not modRunner.gProgValid Then Exit Sub
    Dim w As Double
    w = mBarWidth * (modRunner.gProgPercent / 100#)
    If w < 0 Then w = 0
    If w > mBarWidth Then w = mBarWidth
    lblBarFill.Width = w
    lblPercent.Caption = Format$(modRunner.gProgPercent, "0.0") & "%"
    lblStatus.Caption = "第 " & CStr(modRunner.gProgGroup) & "/" & _
                        CStr(modRunner.gProgGroupTotal) & " 组（迭代单元 " & _
                        CStr(modRunner.gProgDone) & "/" & CStr(modRunner.gProgTotal) & "）"
End Sub

Private Sub SetRunning(ByVal running As Boolean)
    mRunning = running
    btnStart.Enabled = Not running
    btnStop.Enabled = running
End Sub

' 关窗即取消计算？不——保持与原程序一致：关窗不杀进程，
' 由用户显式点「停止计算」；但关窗后轮询循环仍需退出（me 属隐藏运行）
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    ' 计算中关窗：仅提醒，不阻断（轮询循环持引用继续跑完，结果照常写回）
    If mRunning And modRunner.gPid > 0 Then
        MsgBox "计算仍在进行。关闭面板不会终止计算，完成后结果照常写回；" & vbCrLf & _
               "如需终止请先点「停止计算」。", vbInformation, modConfig.APP_TITLE
    End If
End Sub
