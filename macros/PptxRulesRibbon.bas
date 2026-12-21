Attribute VB_Name = "PptxRulesRibbon"
Option Explicit

' =====================================================================
' pptx-templates リボン連携モジュール
' ---------------------------------------------------------------------
' アドイン (.ppam) のリボンボタン (customUI14.xml の onAction) から
' PptxRules モジュールのマクロを呼ぶための橋渡し。
' リボンのコールバックは引数 (control As IRibbonControl) が必須で、
' 引数なしのマクロを直接 onAction に指定するとエラーになるため、
' ここで受けて本体を呼ぶ。
' .bas 単体で使う場合は不要 (Alt+F8 から本体を直接実行する)。
' =====================================================================

Public Sub RibbonApplyAll(control As IRibbonControl)
    ApplyAllFormatting
End Sub

Public Sub RibbonLineSpacing(control As IRibbonControl)
    ApplyLineSpacing
End Sub

Public Sub RibbonUnifyFonts(control As IRibbonControl)
    UnifyFonts
End Sub

Public Sub RibbonRemovePeriods(control As IRibbonControl)
    RemoveBulletPeriods
End Sub

Public Sub RibbonRemoveUnderlines(control As IRibbonControl)
    RemoveUnderlines
End Sub

Public Sub RibbonFixUnits(control As IRibbonControl)
    FixUnitSpacing
End Sub

Public Sub RibbonFormatCharts(control As IRibbonControl)
    FormatCharts
End Sub

Public Sub RibbonStampFooter(control As IRibbonControl)
    StampFooter
End Sub
