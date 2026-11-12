Attribute VB_Name = "modLayout"
'*****************************************************************************
' modLayout.bas  -  B 通道 Excel 壳：三 sheet 排版（模块15 / XCTL 移植）
'*****************************************************************************
' 设计依据：《架构设计_A内核收口_BExcel壳.md》 §4.4、§4.5
' 排版参数逐条对照 reference 源码：
'   - 优化方案 =「优化单排版」(模块15:468-513) + XCYH 列宽修正 (模块15:437-443)；
'   - 提料单   =「XCTL」(模块15:551-606) +「型材提料签名栏目」(模块15:618-666)；
'   - 汇总与告警 = 无 VBA 原型，风格对齐（楷体加粗边框）。
' 有意不移植项（记账缺陷，§3 决裂原则）：
'   - 长度列 +50 虚高（模块2:234）——利用率/长度一律用 JSON 真值；
'   - 支数 -0.5 抹零（模块2:242）；
'   - 提料单总重公式 件长/1000×采购支数×米重（模块15:589）→ 改整支实重口径
'     （公式已在 modData.WritePickupRows 按 来料长度/1000×根数×米重 计算）。
' 硬约束：排版所用任何字符串不得含「新增」二字。
'*****************************************************************************

Option Explicit

' ---------------------------------------------------------------------------
' LayoutPlanSheet：优化方案排版（移植「优化单排版」）
' ---------------------------------------------------------------------------
Public Sub LayoutPlanSheet(ByVal ws As Worksheet)
    Dim lastRow As Long
    Dim i As Long

    On Error GoTo fail
    Application.ScreenUpdating = False

    ws.Activate   ' 排版例外允许 Activate（VBA 排版惯例，§7.2）

    ' 全表：边框 / 加粗 12 号楷体居中（模块15:471-473 + §4.4 楷体口径）
    With ws.UsedRange
        .Borders.LineStyle = 1
        .Font.Name = "楷体"
        .Font.size = 12
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
    End With

    ' 列宽：A=12 B=30 C=30 D=25 E..G=6 H=9
    ' （模块15:475-482 + XCYH 模块15:439-442 的 B/C=30 修正）
    ws.Columns(1).ColumnWidth = 12
    ws.Columns(2).ColumnWidth = 30
    ws.Columns(3).ColumnWidth = 30
    ws.Columns(4).ColumnWidth = 25
    ws.Columns(5).ColumnWidth = 6
    ws.Columns(6).ColumnWidth = 6
    ws.Columns(7).ColumnWidth = 6
    ws.Columns(8).ColumnWidth = 9

    ' 标题 A1:H1 合并、行高 30、20 号居中（模块15:484-492）
    With ws.Range("A1:H1")
        .Merge
        .HorizontalAlignment = xlCenter
    End With
    ws.Rows(1).RowHeight = 30
    ws.Range("A1").Font.size = 20

    ' 第 2 行项目信息：A2="项目名称:" B2:C2 合并、D2="项目编号:" E2:H2 合并、16 号
    With ws.Range("B2:C2")
        .Merge
        .HorizontalAlignment = xlCenter
    End With
    With ws.Range("E2:H2")
        .Merge
        .HorizontalAlignment = xlCenter
    End With
    ws.Rows(2).RowHeight = 25
    ws.Range("A2:H2").Font.size = 16

    ' 数据区行高统一 22（本版无图片导入，不设模块15 的 75 图位行高）
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For i = 4 To lastRow
        ws.Rows(i).RowHeight = 22
    Next i

    ' 需求明细行 B:H 合并
    MergeRowsByLabel ws, "需求明细:", "B", "H", lastRow
    ' 求解失败行 B:H 合并
    MergeRowsByLabel ws, "求解失败:", "B", "H", lastRow
    ' 方案表头行 B:D 合并（下料方案，模块15:225）
    MergeRowsByLabel ws, "下料方案", "B", "D", lastRow
    ' 方案行逐行 B:D 合并（模块15:232-233 对每个方案行合并同口径）
    For i = 4 To lastRow
        If CStr(ws.Cells(i, 1).Value) Like "*#" Then
            ws.Range("B" & CStr(i) & ":D" & CStr(i)).Merge
        End If
    Next i
    ' 合计行标签 A:C 合并
    MergeRowsByLabel ws, "支数合计:", "A", "C", lastRow

    ' 页面设置（模块15:496-499、501）
    With ws.PageSetup
        .PrintTitleRows = "$1:$2"
        .PrintArea = ""
        .CenterFooter = "第 &P 页，共 &N 页"
    End With

    ' 分页预览缩放 65（模块15:511-512）
    ws.Activate
    ActiveWindow.View = xlPageBreakPreview
    ActiveWindow.Zoom = 65

    Application.ScreenUpdating = True
    Exit Sub
fail:
    Application.ScreenUpdating = True
    ' 排版失败不阻断数据交付：静默（数据已写好）
End Sub

' 在 A 列找到 label 的行，把 colFrom:colTo 合并（每行至多一次，全表扫描）
Private Sub MergeRowsByLabel(ByVal ws As Worksheet, ByVal label As String, _
                             ByVal colFrom As String, ByVal colTo As String, _
                             ByVal lastRow As Long)
    Dim i As Long
    Dim hit As Boolean
    For i = 1 To lastRow
        hit = (CStr(ws.Cells(i, 1).Value) = label)
        If Not hit Then hit = (CStr(ws.Cells(i, 2).Value) = label)
        If hit Then
            With ws.Range(colFrom & CStr(i) & ":" & colTo & CStr(i))
                .Merge
                .HorizontalAlignment = xlLeft
            End With
        End If
    Next i
End Sub

' ---------------------------------------------------------------------------
' LayoutPickupSheet：提料单排版（移植「XCTL」+「型材提料签名栏目」）
' ---------------------------------------------------------------------------
Public Sub LayoutPickupSheet(ByVal ws As Worksheet)
    Dim lastRow As Long

    On Error GoTo fail
    Application.ScreenUpdating = False

    ws.Activate

    ' 全表：楷体 12 号加粗、边框、居中（XCTL 模块15:554-558）
    With ws.UsedRange
        .Borders.LineStyle = 1
        .Font.Name = "楷体"
        .Font.size = 12
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
    End With

    ' 列宽（模块15:648-656）：A=4 B=20 C=20 D=15 E/F/G=10；H..K 对齐提料单跨度
    ws.Columns(1).ColumnWidth = 4
    ws.Columns(2).ColumnWidth = 20
    ws.Columns(3).ColumnWidth = 20
    ws.Columns(4).ColumnWidth = 15
    ws.Columns(5).ColumnWidth = 10
    ws.Columns(6).ColumnWidth = 10
    ws.Columns(7).ColumnWidth = 10
    ws.Columns(8).ColumnWidth = 10
    ws.Columns(9).ColumnWidth = 6
    ws.Columns(10).ColumnWidth = 10
    ws.Columns(11).ColumnWidth = 12

    ' 标题：A1:K1 合并、行高 30、25 号（模块15:553、577-578、660-661）
    With ws.Range("A1:K1")
        .Merge
        .HorizontalAlignment = xlCenter
    End With
    ws.Rows(1).RowHeight = 30
    ws.Range("A1").Font.size = 25

    ' 项目信息行（模块15:597-601 版式）：A2:C2、D2:G2 合并，行高 15
    With ws.Range("A2:C2")
        .Merge
        .HorizontalAlignment = xlLeft
    End With
    With ws.Range("D2:G2")
        .Merge
        .HorizontalAlignment = xlLeft
    End With
    ws.Rows(2).RowHeight = 15

    ' 米重/总重列数字格式（米重表口径：kg/m 保留 2 位小数，§8 默认决策）
    ' lastRow 取 A 列（合计行"合计"与签名行"设计:"都在 A 列，确保覆盖）
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    ws.Range("F4:G" & CStr(lastRow)).NumberFormat = "0.00"

    ' 合计行 A:C 合并
    MergeRowsByLabel ws, "合计", "A", "C", lastRow

    ' 签名栏目行（模块15:618-639）：设计/校对/审核/仓库/采购/领料，
    ' 两两合并（A:B、D:E、F:G、H:I、J:K），行高 30，左对齐
    Dim sigRow As Long
    sigRow = FindRowWithLabel(ws, "设计:", lastRow)
    If sigRow > 0 Then
        ws.Rows(sigRow).RowHeight = 30
        ws.Range("A" & CStr(sigRow) & ":B" & CStr(sigRow)).Merge
        ws.Range("D" & CStr(sigRow) & ":E" & CStr(sigRow)).Merge
        ws.Range("F" & CStr(sigRow) & ":G" & CStr(sigRow)).Merge
        ws.Range("H" & CStr(sigRow) & ":I" & CStr(sigRow)).Merge
        ws.Range("J" & CStr(sigRow) & ":K" & CStr(sigRow)).Merge
        ws.Range("A" & CStr(sigRow) & ":K" & CStr(sigRow)).HorizontalAlignment = xlLeft
    End If

    ' 横向打印（模块15「横向打印」；XCTL 是备料单，横向才放得下 K 列）
    ws.PageSetup.Orientation = xlLandscape
    With ws.PageSetup
        .PrintTitleRows = "$1:$3"
        .PrintArea = ""
        .CenterFooter = "第 &P 页，共 &N 页"
    End With

    Application.ScreenUpdating = True
    Exit Sub
fail:
    Application.ScreenUpdating = True
End Sub

' ---------------------------------------------------------------------------
' LayoutSummarySheet：汇总与告警排版（无 VBA 原型，风格对齐）
' ---------------------------------------------------------------------------
Public Sub LayoutSummarySheet(ByVal ws As Worksheet)
    On Error GoTo fail
    Application.ScreenUpdating = False

    With ws.UsedRange
        .Borders.LineStyle = 1
        .Font.Name = "楷体"
        .Font.size = 12
        .Font.Bold = True
        .HorizontalAlignment = xlLeft
    End With

    ws.Columns(1).ColumnWidth = 6
    ws.Columns(2).ColumnWidth = 28
    ws.Columns(3).ColumnWidth = 24
    ws.Columns(4).ColumnWidth = 10
    ws.Columns(5).ColumnWidth = 12
    ws.Columns(6).ColumnWidth = 12

    ' 标题 A1:F1 合并
    With ws.Range("A1:F1")
        .Merge
        .HorizontalAlignment = xlCenter
    End With
    ws.Rows(1).RowHeight = 30
    ws.Range("A1").Font.size = 18

    ws.PageSetup.PrintArea = ""
    Application.ScreenUpdating = True
    Exit Sub
fail:
    Application.ScreenUpdating = True
End Sub

' 在 A 列找含 label 的行号，找不到返回 0
Private Function FindRowWithLabel(ByVal ws As Worksheet, ByVal label As String, _
                                  ByVal lastRow As Long) As Long
    Dim i As Long
    For i = 1 To lastRow
        If CStr(ws.Cells(i, 1).Value) = label Then
            FindRowWithLabel = i
            Exit Function
        End If
    Next i
    FindRowWithLabel = 0
End Function
