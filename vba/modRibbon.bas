Attribute VB_Name = "modRibbon"
'*****************************************************************************
' modRibbon.bas - Ribbon「切割优化」选项卡回调
'*****************************************************************************
' 主界面为 Ribbon 自定义选项卡（对齐原插件），Excel 启动不自动弹窗；
' 参数统一走「配置中心」，Ribbon 不再有「参数设置」入口（用户 2026-11-28）；
' 优化面板 frmOptimize 仅作运行监视（进度/日志），由工具栏按需打开。
' customUI.xml 由 tools/build_addin.ps1 在保存 .xlam 后注入 OPC 包。
'*****************************************************************************

Option Explicit

Public gRibbon As Object

' Ribbon 加载回调（customUI.xml onLoad）
Public Sub OnRibbonLoad(ByVal ribbon As Object)
    Set gRibbon = ribbon
End Sub

' Excel 是否已加载 customUI（onLoad 被调用过）
Public Function IsRibbonLoaded() As Boolean
    IsRibbonLoaded = Not (gRibbon Is Nothing)
End Function

' 刷新 Ribbon（按钮标签「一键优化 / 重新优化」）
Public Sub RefreshRibbon()
    On Error Resume Next
    If Not gRibbon Is Nothing Then gRibbon.Invalidate
    On Error GoTo 0
End Sub

Public Sub OnNewTemplate(Optional ByVal control As Object)
    modPanel.NewTemplate
End Sub

Public Sub OnMergeRows(Optional ByVal control As Object)
    modData.MergeInputRows
End Sub

Public Sub OnOptimize(Optional ByVal control As Object)
    modPanel.RibbonOptimize
End Sub

Public Sub OnStop(Optional ByVal control As Object)
    modPanel.RibbonStop
End Sub

Public Sub OnConfigs(Optional ByVal control As Object)
    modConfigUI.ShowConfigCenter
End Sub

Public Sub OnShowResult(Optional ByVal control As Object)
    modPanel.ShowResult
End Sub

Public Sub OnShowHelp(Optional ByVal control As Object)
    modPanel.ShowHelp
End Sub

Public Function GetOptimizeLabel(control As Object) As String
    If modPanel.HasLastRunSucceeded() Then
        GetOptimizeLabel = "重新优化"
    Else
        GetOptimizeLabel = "一键优化"
    End If
End Function
