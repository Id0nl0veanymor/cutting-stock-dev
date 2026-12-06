Attribute VB_Name = "modApply"
'*****************************************************************************
' modApply.bas - 版式补丁落笔（T26，2026-12-04）
'*****************************************************************************
' 全项目唯一"懂 Excel 呈现"的模块：把引擎随 payload["layout"] 下发的版式补丁
' 一次写到「优化方案」表上（值/格式/合并/行高列宽/边框/打印/视图）。
' 版式唯一真相源在 cutter_layout._plan（exe 侧），本模块只做忠实翻译，
' 不含任何版式常量（PATCH_FONT 除外，须与 cutter_layout.FONT_CN 同步）。
' 补丁 schema（cutter_layout.layout_patch，JSON v1.1）：
'   col_widths  {"A":18,...}                Excel 界面列宽值
'   row_heights [[行号, 磅], ...]
'   merges      ["A1:H1", ...]
'   cells       [{"r","c","v"?,"f":[字号,加粗],"a":"left|center|right",
'                "i"?:缩进,"w"?:换行,"fmt"?:NumberFormat（先置后写）}]
'   borders     [{"r","c","e":{"left|right|top|bottom":
'                "thin|thin_gray|medium|thick"}}]   thin_gray=细分灰线
'   page        {orientation,paper,fit_width,fit_height,center_h,
'                margins[左右上下页眉页脚](英寸),title_rows,area,
'                footer,footer_font,footer_size}
'   view        {gridlines,zoom}
' 任何一步失败 → 尽力清场后返回错误描述，由 modData.WriteBack 回退旧版式
' 路径（modData.WritePlanGroups + modLayout.LayoutPlanSheet +
' modRunner.RunLayoutPass，保留至 T27 收口）。
'*****************************************************************************

Option Explicit

' 与 cutter_layout.FONT_CN 同步（单元格字体名不在补丁里逐格携带）
Private Const PATCH_FONT As String = "微软雅黑"

' 协议版本：与 multi_profile.JSON_VERSION 一致；modData.WriteBack 以此判定
' payload 是否携带可消费的版式补丁（缺失/版本不符 → 回退旧路径）
Public Const PATCH_VERSION As String = "1.1"

Public Function ApplySheetPatch(ByVal ws As Worksheet, ByVal patch As Object) As String
    Dim errDsc As String
    Dim cellList As Object
    Dim rec As Object
    Dim maxR As Long, maxC As Long
    Dim arr() As Variant
    Dim styleGroups As Object       ' A1b: 样式键 -> (行号 -> Collection(列号))
    Dim fmtGroups As Object         ' A1b: fmt值 -> (列号 -> Collection(行号))
    Dim hGroups As Object           ' A1b: 边|线径 -> (行号 -> Collection(列号)) 横边
    Dim vGroups As Object           ' A1b: 边|线径 -> (列号 -> Collection(行号)) 竖边
    Dim sr As Object, dCols As Object, inner As Object
    Dim key As String, fv As String, gKey As String, ek As Variant
    Dim rr As Long, cc As Long
    Dim cs As Collection
    Dim segRange As Range
    Dim sk As Variant, rk As Variant, ck As Variant, fk As Variant
    Dim parts() As String
    Dim i As Long, j As Long
    Dim rowsArr As Variant, csArr As Variant
    Dim c1 As Long, c2 As Long, r1 As Long, r2 As Long
    Dim m As Variant, pair As Variant, b As Variant, e As Object
    Dim edgeId As XlBordersIndex
    Dim st As String
    Dim cw As Object, colKey As Variant
    Dim pg As Object, vw As Object

    On Error GoTo fail

    ' 0) 目标表应为 RebuildSheet 新建的空白表；合并与格式清一次作保险
    ws.Cells.MergeCells = False
    ws.Cells.ClearFormats

    Set cellList = patch("cells")

    ' ---------------------------------------------------------------
    ' A1b（2026-12-06）：单次预扫描，同时聚合三组"段"结构，消除逐格 COM：
    '   fmtGroups  —— 步骤 1 的 NumberFormat 按列连续行段整段赋值；
    '   styleGroups —— 步骤 3 的样式按键分组后行内连续列并段、段级 Union，
    '                  属性赋值降为组数×8（原版逐格 Union 是 O(格数) 次调用）；
    '   hGroups/vGroups —— 步骤 7 的边框按 (方向,线径) 分组，横边整行连续、
    '                  竖边整列连续，段级赋值（原版每格 4 边 ×3 属性）。
    ' 语义等价：聚合只改变 COM 调用粒度，逐格最终状态与 T26 原版一致。
    ' ---------------------------------------------------------------
    Set fmtGroups = CreateObject("Scripting.Dictionary")
    Set styleGroups = CreateObject("Scripting.Dictionary")
    Set hGroups = CreateObject("Scripting.Dictionary")
    Set vGroups = CreateObject("Scripting.Dictionary")
    For Each rec In cellList
        If rec.Exists("fmt") Then
            fv = CStr(rec("fmt"))
            Set inner = NestedDict(fmtGroups, fv)
            cc = CLng(rec("c"))
            If inner.Exists(cc) Then
                inner(cc).Add CLng(rec("r"))
            Else
                Set cs = New Collection
                cs.Add CLng(rec("r"))
                inner.Add cc, cs
            End If
        End If
        key = CStr(rec("f")(1)) & "|" & IIf(CBool(rec("f")(2)), "1", "0") & "|" & _
              CStr(rec("a")) & "|" & CStr(CLng(rec("i"))) & "|" & _
              IIf(CBool(rec("w")), "1", "0")
        Set sr = NestedDict(styleGroups, key)
        rr = CLng(rec("r"))
        If sr.Exists(rr) Then
            sr(rr).Add CLng(rec("c"))
        Else
            Set cs = New Collection
            cs.Add CLng(rec("c"))
            sr.Add rr, cs
        End If
    Next rec
    For Each b In patch("borders")
        Set e = b("e")
        rr = CLng(b("r"))
        cc = CLng(b("c"))
        For Each ek In e.Keys
            edgeId = EdgeConst(CStr(ek))
            If edgeId <> 0 Then                ' 未知边名跳过（补丁不含，防御）
                st = CStr(e(ek))
                gKey = CLng(edgeId) & "|" & st
                If ek = "left" Or ek = "right" Then
                    Set inner = NestedDict(vGroups, gKey)
                    If inner.Exists(cc) Then
                        inner(cc).Add rr
                    Else
                        Set cs = New Collection
                        cs.Add rr
                        inner.Add cc, cs
                    End If
                Else
                    Set inner = NestedDict(hGroups, gKey)
                    If inner.Exists(rr) Then
                        inner(rr).Add cc
                    Else
                        Set cs = New Collection
                        cs.Add cc
                        inner.Add rr, cs
                    End If
                End If
            End If
        Next ek
    Next b

    ' 1) fmt：值批量写入前先置 NumberFormat（防 "83%" 被强转数值——T23 教训）。
    '    A1b：按列连续行段整段赋值（段内行号连续，逐格最终状态与原版一致）。
    '    注意 VBA 的 Or 不短路：边界判断必须 If/ElseIf 嵌套，不能合并条件。
    For Each fk In fmtGroups.Keys
        Set dCols = fmtGroups(fk)
        For Each ck In dCols.Keys
            rowsArr = SortLongs(dCols(ck))
            c1 = CLng(ck)
            r1 = rowsArr(1)
            For i = 2 To UBound(rowsArr) + 1
                If i > UBound(rowsArr) Then
                    r2 = rowsArr(i - 1)
                    ws.Range(ws.Cells(r1, c1), ws.Cells(r2, c1)).NumberFormat = fk
                ElseIf rowsArr(i) <> rowsArr(i - 1) + 1 Then
                    r2 = rowsArr(i - 1)
                    ws.Range(ws.Cells(r1, c1), ws.Cells(r2, c1)).NumberFormat = fk
                    r1 = rowsArr(i)
                End If
            Next i
        Next ck
    Next fk

    ' 2) 值 → 2D 数组一次写（只写非空 v，避免逐格 COM 往返；T26 原版即如此）
    For Each rec In cellList
        If rec.Exists("v") Then
            If CLng(rec("r")) > maxR Then maxR = CLng(rec("r"))
            If CLng(rec("c")) > maxC Then maxC = CLng(rec("c"))
        End If
    Next rec
    If maxR > 0 And maxC > 0 Then
        ReDim arr(1 To maxR, 1 To maxC)
        For Each rec In cellList
            If rec.Exists("v") Then
                arr(CLng(rec("r")), CLng(rec("c"))) = CStr(rec("v"))
            End If
        Next rec
        ws.Range(ws.Cells(1, 1), ws.Cells(maxR, maxC)).Value = arr
    End If

    ' 3) 样式按 (字号,加粗,对齐,缩进,换行) 分组批量赋（此刻全部单元格尚未合并；
    '    合并后显示取左上角样式，与引擎渲染簿口径一致）。
    '    A1b：组内按行聚合、行内连续列并段、段级 Union —— Union 次数从 O(格数)
    '    降为 O(段数)，8 项属性赋值从 O(格数) 降为 O(组数)。
    For Each sk In styleGroups.Keys
        Set sr = styleGroups(sk)
        Set segRange = Nothing
        For Each rk In sr.Keys
            csArr = SortLongs(sr(rk))
            rr = CLng(rk)
            c1 = csArr(1)
            c2 = c1
            For j = 2 To UBound(csArr)
                If csArr(j) = c2 + 1 Then
                    c2 = csArr(j)
                Else
                    UnionSeg segRange, ws, rr, rr, c1, c2
                    c1 = csArr(j)
                    c2 = c1
                End If
            Next j
            UnionSeg segRange, ws, rr, rr, c1, c2
        Next rk
        If Not segRange Is Nothing Then
            parts = Split(CStr(sk), "|")
            With segRange
                .Font.Name = PATCH_FONT
                .Font.Size = CDbl(parts(0))
                .Font.Bold = (parts(1) = "1")
                .Font.Color = RGB(0, 0, 0)
                .HorizontalAlignment = AlignConst(parts(2))
                .VerticalAlignment = xlVAlignCenter
                .IndentLevel = CLng(parts(3))
                .WrapText = (parts(4) = "1")
            End With
        End If
    Next sk

    ' 4) 合并区 → 5) 行高 → 6) 列宽 → 7) 边框（A1b 段级赋值，线径表见 SetBorder）
    Dim mVar As Variant
    For Each mVar In patch("merges")
        ws.Range(CStr(mVar)).Merge
    Next mVar

    Dim pairVar As Variant
    For Each pairVar In patch("row_heights")
        ws.Rows(CLng(pairVar(1))).RowHeight = CDbl(pairVar(2))
    Next pairVar

    Set cw = patch("col_widths")
    For Each colKey In cw.Keys
        ws.Columns(CStr(colKey) & ":" & CStr(colKey)).ColumnWidth = CDbl(cw(colKey))
    Next colKey

    ' 7) 边框：横边 = 行内连续列段 Range(r, c1:c2)；竖边 = 列内连续行段
    '    Range(r1:r2, c)。Excel 中相邻格共享网格线，段级赋值与逐格等价。
    ApplyBorderSegs ws, hGroups, True
    ApplyBorderSegs ws, vGroups, False

    ' 8) 打印版式：A4 横版、fitToPage、水平居中、页边距、标题行/区域、页脚。
    '    逐属性尽力而为（2026-12-04 真机教训）：PageSetup 依赖打印上下文，
    '    可见会话/面板窗体等状态下个别属性可能 1004（实测 FitToPagesTall=0
    '    会抛错，"不限页数"须赋 False）。打印设置残缺 ≠ 版式失败——绝不能
    '    因此触发整表回退（回退的开簿/关簿窗口折腾才是真正要消灭的），只有
    '    内容/版式（步骤 0-7）失败才回退。
    Set pg = patch("page")
    On Error Resume Next
    With ws.PageSetup
        .PrintTitleRows = CStr(pg("title_rows"))
        .PrintArea = CStr(pg("area"))
        .Orientation = OrientConst(CStr(pg("orientation")))
        .PaperSize = CLng(pg("paper"))
        .Zoom = False                       ' 先关缩放，fitToPage 才生效
        .FitToPagesWide = CLng(pg("fit_width"))
        If CLng(pg("fit_height")) = 0 Then
            .FitToPagesTall = False         ' 0 在部分会话下 1004；False=不限页数
        Else
            .FitToPagesTall = CLng(pg("fit_height"))
        End If
        .CenterHorizontally = CBool(pg("center_h"))
        .LeftMargin = Application.InchesToPoints(CDbl(pg("margins")(1)))
        .RightMargin = Application.InchesToPoints(CDbl(pg("margins")(2)))
        .TopMargin = Application.InchesToPoints(CDbl(pg("margins")(3)))
        .BottomMargin = Application.InchesToPoints(CDbl(pg("margins")(4)))
        .HeaderMargin = Application.InchesToPoints(CDbl(pg("margins")(5)))
        .FooterMargin = Application.InchesToPoints(CDbl(pg("margins")(6)))
        .RightFooter = "&""" & CStr(pg("footer_font")) & """&" & _
                       CStr(pg("footer_size")) & CStr(pg("footer"))
    End With

    ' 9) 视图归位（普通视图、缩放、网格线；窗口属 ActiveWindow，需先激活表）。
    '    同上：视图属呈现层，残缺可容忍，失败不回退。
    Set vw = patch("view")
    ws.Activate
    ActiveWindow.View = xlNormalView
    If vw.Exists("gridlines") Then ActiveWindow.DisplayGridlines = CBool(vw("gridlines"))
    If vw.Exists("zoom") Then ActiveWindow.Zoom = CLng(vw("zoom"))
    On Error GoTo fail

    ApplySheetPatch = ""
    Exit Function

fail:
    ' 落笔失败 → 尽力清场（值/合并/格式），回退旧路径从空白表重写
    errDsc = Err.Description            ' 先取描述：On Error 语句会重置 Err
    On Error Resume Next
    ws.Cells.MergeCells = False
    ws.Cells.ClearFormats
    ws.Cells.ClearContents
    On Error GoTo 0
    ApplySheetPatch = errDsc
End Function

' 对齐文本 → XlHAlign 常量（缩进只出现在左/右对齐格，居中不带缩进）
Private Function AlignConst(ByVal s As String) As Long
    Select Case s
        Case "left":  AlignConst = xlHAlignLeft
        Case "right": AlignConst = xlHAlignRight
        Case Else:    AlignConst = xlHAlignCenter
    End Select
End Function

' 方向文本 → XlOrientation 常量
Private Function OrientConst(ByVal s As String) As Long
    If s = "portrait" Then
        OrientConst = xlPortrait
    Else
        OrientConst = xlLandscape
    End If
End Function

' 边名文本 → XlBordersIndex；未知名返回 0（A1b 预扫描用，补丁不含未知名）
Private Function EdgeConst(ByVal s As String) As XlBordersIndex
    Select Case s
        Case "left":   EdgeConst = xlEdgeLeft
        Case "right":  EdgeConst = xlEdgeRight
        Case "top":    EdgeConst = xlEdgeTop
        Case "bottom": EdgeConst = xlEdgeBottom
        Case Else:     EdgeConst = 0
    End Select
End Function

' ---------------------------------------------------------------------------
' A1b 聚合辅助（2026-12-06）：以下 5 个函数只服务于 ApplySheetPatch 的
' 段级 COM 批量赋值；语义为"聚合调用粒度"，不改变逐格最终状态。
' ---------------------------------------------------------------------------

' 外层字典 key1（字符串）→ 内层字典 key2（Long）→ Collection；缺失即建。
Private Function NestedDict(ByVal outer As Object, ByVal key1 As String) As Object
    Dim inner As Object
    If outer.Exists(key1) Then
        Set inner = outer(key1)
    Else
        Set inner = CreateObject("Scripting.Dictionary")
        outer.Add key1, inner
    End If
    Set NestedDict = inner
End Function

' Collection(Long) 升序排序数组（1-based；段扫描前必须排序）。
' 集合规模 ≤ 每行/列格子数（≤10），插入排序足够。
Private Function SortLongs(ByVal coll As Collection) As Variant
    Dim n As Long, i As Long, j As Long, t As Long
    Dim a() As Long
    n = coll.Count
    If n = 0 Then
        SortLongs = Array()
        Exit Function
    End If
    ReDim a(1 To n)
    For i = 1 To n
        a(i) = coll(i)
    Next i
    For i = 2 To n
        t = a(i)
        j = i - 1
        Do While j >= 1
            If a(j) <= t Then Exit Do
            a(j + 1) = a(j)
            j = j - 1
        Loop
        a(j + 1) = t
    Next i
    SortLongs = a
End Function

' 把连续段 [r1..r2]×[c1..c2] 并入累计 Range（Union 段级调用，非逐格）。
Private Sub UnionSeg(ByRef acc As Range, ByVal ws As Worksheet, _
                     ByVal r1 As Long, ByVal r2 As Long, _
                     ByVal c1 As Long, ByVal c2 As Long)
    Dim seg As Range
    Set seg = ws.Range(ws.Cells(r1, c1), ws.Cells(r2, c2))
    If acc Is Nothing Then
        Set acc = seg
    Else
        Set acc = Union(acc, seg)
    End If
End Sub

' 线径表（与 T26 PatchSide 一致）：thin=黑细线  thin_gray=细分灰线（明细行间）
' medium=中粗  thick=粗线；未知样式 → 无边。
Private Sub SetBorder(ByVal brd As Border, ByVal styleName As String)
    brd.LineStyle = xlContinuous
    Select Case styleName
        Case "thin":      brd.Weight = xlThin:   brd.Color = RGB(0, 0, 0)
        Case "thin_gray": brd.Weight = xlThin:   brd.Color = RGB(166, 166, 166)
        Case "medium":    brd.Weight = xlMedium: brd.Color = RGB(0, 0, 0)
        Case "thick":     brd.Weight = xlThick:  brd.Color = RGB(0, 0, 0)
        Case Else:        brd.LineStyle = xlNone
    End Select
End Sub

' 边框段级赋值：groups = (edge|线径 -> (固定索引 -> Collection(变动索引)))。
' horizontal=True 横边（固定=行，变动=列）；False 竖边（固定=列，变动=行）。
' 变动索引先排序再按连续段切分，每段一次 3 属性赋值（LineStyle/Weight/Color）。
Private Sub ApplyBorderSegs(ByVal ws As Worksheet, ByVal groups As Object, _
                            ByVal horizontal As Boolean)
    Dim gk As Variant, ik As Variant
    Dim partsArr() As String
    Dim edgeId As XlBordersIndex
    Dim inner As Object
    Dim arr As Variant
    Dim fixedIdx As Long
    Dim s As Long, eEnd As Long, i As Long
    Dim rng As Range

    For Each gk In groups.Keys
        partsArr = Split(CStr(gk), "|")
        edgeId = CLng(partsArr(0))
        Set inner = groups(gk)
        For Each ik In inner.Keys
            arr = SortLongs(inner(ik))
            fixedIdx = CLng(ik)
            s = arr(1)
            For i = 2 To UBound(arr) + 1
                If i > UBound(arr) Then
                    eEnd = arr(i - 1)
                    If horizontal Then
                        Set rng = ws.Range(ws.Cells(fixedIdx, s), ws.Cells(fixedIdx, eEnd))
                    Else
                        Set rng = ws.Range(ws.Cells(s, fixedIdx), ws.Cells(eEnd, fixedIdx))
                    End If
                    SetBorder rng.Borders(edgeId), CStr(partsArr(1))
                ElseIf arr(i) <> arr(i - 1) + 1 Then
                    eEnd = arr(i - 1)
                    If horizontal Then
                        Set rng = ws.Range(ws.Cells(fixedIdx, s), ws.Cells(fixedIdx, eEnd))
                    Else
                        Set rng = ws.Range(ws.Cells(s, fixedIdx), ws.Cells(eEnd, fixedIdx))
                    End If
                    SetBorder rng.Borders(edgeId), CStr(partsArr(1))
                    s = arr(i)
                End If
            Next i
        Next ik
    Next gk
End Sub
