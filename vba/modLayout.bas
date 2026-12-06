Attribute VB_Name = "modLayout"
'*****************************************************************************
' modLayout.bas  -  B 通道 Excel 壳：三 sheet 排版（模块15 / XCTL 移植）
'*****************************************************************************
' 设计依据：《架构设计_A内核收口_BExcel壳.md》 §4.4、§4.5
' 排版参数逐条对照 reference 源码：
'   - 优化方案 =「优化单排版」(模块15:468-513) + XCYH 列宽修正 (模块15:437-443)；
'   - 提料单   = T27（2026-12-05）极简版式：只保留表头加粗/列宽/细边框/数字格式；
'   - 汇总与告警 = T27 极简版式：同上，仅小节标题与表头行加粗。
' 有意不移植项（记账缺陷，§3 决裂原则）：
'   - 长度列 +50 虚高（模块2:234）——利用率/长度一律用 JSON 真值；
'   - 支数 -0.5 抹零（模块2:242）；
'   - 提料单总重公式 件长/1000×采购支数×米重（模块15:589）→ 改整支实重口径
'     （公式已在 modData.WritePickupRows 按 来料长度/1000×根数×米重 计算）。
' 硬约束：排版所用任何字符串不得含「新增」二字。
'*****************************************************************************

Option Explicit

' ---------------------------------------------------------------------------
' LayoutPlanSheet：优化方案排版
' 2026-11-28 版式修订（用户定稿）：
'   列宽 A=12 B=30 C=20 D=20 E=8 F=8 G=14 H=9；
'   顶部项目行/空行移除，组数据从第 2 行开始；
'   型材名称行高 45 字号 16、B:D 合并左对齐（编号信息已移除）；
'   需求明细行高 55 字号 14 自动换行；
'   支数合计标签右对齐；组间空行行高 5 + 上下 xlMedium 分界线；
'   打印标题行仅第 1 行。
' ---------------------------------------------------------------------------
Public Sub LayoutPlanSheet(ByVal ws As Worksheet)
    Dim lastRow As Long
    Dim i As Long

    On Error GoTo fail
    ' ScreenUpdating 由 WriteBack 外层统一管控，本函数不再切换

    ws.Activate   ' 排版例外允许 Activate（VBA 排版惯例，§7.2）

    ' 全表：细边框 / 加粗 12 号等线，默认左对齐
    With ws.UsedRange
        .Borders.LineStyle = 1
        .Font.Name = "等线"
        .Font.Size = 12
        .Font.Bold = True
        .HorizontalAlignment = xlLeft
    End With

    ' 列宽（用户 2026-11-28）：C/D=20，E/F=8，G=14（余料列加宽避免「0（余料）」被截断）
    ws.Columns(1).ColumnWidth = 12
    ws.Columns(2).ColumnWidth = 30
    ws.Columns(3).ColumnWidth = 20
    ws.Columns(4).ColumnWidth = 20
    ws.Columns(5).ColumnWidth = 8
    ws.Columns(6).ColumnWidth = 8
    ws.Columns(7).ColumnWidth = 14
    ws.Columns(8).ColumnWidth = 9

    ' 标题 A1:H1 合并、行高 30、20 号居中
    With ws.Range("A1:H1")
        .Merge
        .HorizontalAlignment = xlCenter
    End With
    ws.rows(1).RowHeight = 30
    ws.Range("A1").Font.Size = 20

    lastRow = ws.Cells(ws.rows.Count, 1).End(xlUp).row

    ' 需求明细行 B:H 合并
    MergeRowsByLabel ws, "需求明细:", "B", "H", lastRow
    ' 求解失败行 B:H 合并
    MergeRowsByLabel ws, "求解失败:", "B", "H", lastRow
    ' 方案表头行 B:D 合并（下料方案）
    MergeRowsByLabel ws, "下料方案", "B", "D", lastRow
    ' 方案行逐行 B:D 合并
    For i = 2 To lastRow
        If Right$(CStr(ws.Cells(i, 1).value), 1) = "#" Then
            ws.Range("B" & CStr(i) & ":D" & CStr(i)).Merge
        End If
    Next i
    ' 合计行标签 A:C 合并
    MergeRowsByLabel ws, "支数合计:", "A", "C", lastRow

    ' 行高/字号/对齐/分界线逐行处理（组数据从第 2 行开始）
    For i = 2 To lastRow
        Select Case CStr(ws.Cells(i, 1).value)
            Case "型材名称:"
                ' 组头行：行高 45、字号 16、B:D 合并（名称已无编号列）
                ws.rows(i).RowHeight = 45
                ws.Range("A" & CStr(i) & ":H" & CStr(i)).Font.Size = 16
                ws.Range("B" & CStr(i) & ":D" & CStr(i)).Merge
                ws.Range("B" & CStr(i)).HorizontalAlignment = xlLeft
                ws.Cells(i, 6).HorizontalAlignment = xlCenter
                ws.Cells(i, 8).HorizontalAlignment = xlCenter
                ' 与上一组之间的组间空行：行高 5 + 上下 xlMedium 分界线
                If i > 2 Then ApplyGroupSeparator ws, i - 1
            Case "需求明细:"
                ' 需求明细行：行高 55、字号 14、自动换行（内容含 4 空格分隔）
                ws.rows(i).RowHeight = 55
                ws.Range("A" & CStr(i) & ":H" & CStr(i)).Font.Size = 14
                ws.Range("B" & CStr(i)).WrapText = True
            Case "支数合计:"
                ' 合计行：标签右对齐（贴计数），数值列居中
                ws.Cells(i, 1).HorizontalAlignment = xlRight
                ws.Cells(i, 4).HorizontalAlignment = xlCenter
                ws.Cells(i, 6).HorizontalAlignment = xlCenter
                ws.Cells(i, 8).HorizontalAlignment = xlCenter
            Case Else
                ws.rows(i).RowHeight = 22
                If CStr(ws.Cells(i, 1).value) = "序号" Then
                    ws.Cells(i, 5).Resize(1, 4).HorizontalAlignment = xlCenter
                ElseIf Right$(CStr(ws.Cells(i, 1).value), 1) = "#" Then
                    ws.Cells(i, 5).Resize(1, 4).HorizontalAlignment = xlCenter
                End If
        End Select
    Next i

    ' 页面设置：标题行仅第 1 行（项目行已移除）
    With ws.PageSetup
        .PrintTitleRows = "$1:$1"
        .PrintArea = ""
        .CenterFooter = "第 &P 页，共 &N 页"
    End With

    ' 视图切换已统一由 modRunner.RunLayoutPass 末尾单点收口（避免来回切换造成闪屏）

    Exit Sub
fail:
    ' ScreenUpdating 由外层恢复中；排版失败不阻断数据交付
    ' （数据已写好，版式只是锦上添花）
End Sub

' 组间分界行：行高 5，A:H 合并为一个单元格，仅上、下边框 xlMedium 实线（用户 2026-11-28 定稿）
Private Sub ApplyGroupSeparator(ByVal ws As Worksheet, ByVal r As Long)
    With ws.Range("A" & CStr(r) & ":H" & CStr(r))
        .rows(1).RowHeight = 5
        If Not CBool(.MergeCells) Then .Merge   ' A:H 横向合并，行内不显示竖线
        With .Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlMedium
        End With
        With .Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlMedium
        End With
        .Borders(xlEdgeLeft).LineStyle = xlNone    ' 左右不画线：仅保留上下中等实线
        .Borders(xlEdgeRight).LineStyle = xlNone
    End With
End Sub

' 在 A 列找到 label 的行，把 colFrom:colTo 合并（每行至多一次，全表扫描）
Private Sub MergeRowsByLabel(ByVal ws As Worksheet, ByVal label As String, _
                             ByVal colFrom As String, ByVal colTo As String, _
                             ByVal lastRow As Long)
    Dim i As Long
    Dim hit As Boolean
    For i = 1 To lastRow
        hit = (CStr(ws.Cells(i, 1).value) = label)
        If Not hit Then hit = (CStr(ws.Cells(i, 2).value) = label)
        If hit Then
            With ws.Range(colFrom & CStr(i) & ":" & colTo & CStr(i))
                .Merge
                .HorizontalAlignment = xlLeft
            End With
        End If
    Next i
End Sub

' ---------------------------------------------------------------------------
' LayoutPickupSheet：提料单极简版式（T27，2026-12-05）
' 目标：条目清晰 + 快。仅表头加粗、列宽、UsedRange 细边框、米重/总重 0.00。
' 不做：Activate、标题/签名合并、行高、逐格对齐、页面设置。
' ---------------------------------------------------------------------------
Public Sub LayoutPickupSheet(ByVal ws As Worksheet)
    Dim lastRow As Long
    Dim widths As Variant
    Dim i As Long

    On Error GoTo fail
    ' ScreenUpdating 由 WriteBack 外层统一管控，本函数不再切换

    ' 标题 A1:K1 合并，避免细边框穿过标题文字（单次操作）
    ws.Range("A1:K1").Merge

    ' 全表字体统一，先清掉加粗；仅表头行加粗居中
    With ws.UsedRange
        .Font.Name = "等线"
        .Font.Size = 12
        .Font.Bold = False
        .Borders.LineStyle = xlContinuous
    End With
    ws.rows(2).Font.Bold = True
    ws.rows(2).HorizontalAlignment = xlCenter
    ws.Range("A1").Font.Bold = True

    ' 列宽 A-K（沿用原提料单宽度）
    widths = Array(4, 20, 20, 15, 10, 10, 10, 10, 6, 10, 12)
    For i = LBound(widths) To UBound(widths)
        ws.Columns(i + 1).ColumnWidth = widths(i)
    Next i

    ' 米重/总重列 0.00（G 列最后一行 = 合计行；签名行 G 列为空）
    lastRow = ws.Cells(ws.rows.Count, 7).End(xlUp).row
    If lastRow >= 3 Then ws.Range("F3:G" & CStr(lastRow)).NumberFormat = "0.00"

    Exit Sub
fail:
    ' 版式失败不阻断数据交付
End Sub

' ---------------------------------------------------------------------------
' LayoutSummarySheet：汇总与告警极简版式（T27，2026-12-05）
' 仅小节标题/表头加粗、列宽、UsedRange 细边框；不做标题字号、行高、页面设置。
' ---------------------------------------------------------------------------
Public Sub LayoutSummarySheet(ByVal ws As Worksheet)
    Dim lastRow As Long
    Dim widths As Variant
    Dim i As Long
    Dim label As String

    On Error GoTo fail
    ' ScreenUpdating 由 WriteBack 外层统一管控，本函数不再切换

    ws.Range("A1:F1").Merge

    With ws.UsedRange
        .Font.Name = "等线"
        .Font.Size = 12
        .Font.Bold = False
        .Borders.LineStyle = xlContinuous
    End With
    ws.Range("A1").Font.Bold = True

    ' 列宽 A-F
    widths = Array(6, 28, 24, 10, 12, 12)
    For i = LBound(widths) To UBound(widths)
        ws.Columns(i + 1).ColumnWidth = widths(i)
    Next i

    ' 仅小节标题（一、二、三、四）与表头行（组名/序号）加粗
    lastRow = ws.Cells(ws.rows.Count, 1).End(xlUp).row
    For i = 1 To lastRow
        label = CStr(ws.Cells(i, 1).value)
        If Left$(label, 2) = "一、" Or Left$(label, 2) = "二、" Or _
           Left$(label, 2) = "三、" Or Left$(label, 2) = "四、" Or _
           label = "组名" Or label = "序号" Then
            ws.rows(i).Font.Bold = True
        End If
    Next i

    Exit Sub
fail:
    ' 版式失败不阻断数据交付
End Sub
