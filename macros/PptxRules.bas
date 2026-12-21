Attribute VB_Name = "PptxRules"
Option Explicit

' =====================================================================
' pptx-templates ルール適用マクロ集 (PowerPoint VBA)
' ---------------------------------------------------------------------
' plugin の rules/RULES.md のうち「整形操作」で表せるものを、手で作った
' 資料・他人が作った資料にも適用できるようにしたもの。
' 生成側 (python-pptx) が生成時にやっている整形と、なるべく同じ結果にする。
'
' 使い方: references の macros/README.md を参照。
' 注意: 実行前に必ず保存すること (VBA の処理は元に戻すのが手間)。
' 対象: アクティブなプレゼンテーション全スライド。
' =====================================================================

Private Const FONT_JP As String = "Yu Gothic"   ' E.5 和文フォント
Private Const FONT_EN As String = "Arial"       ' E.5/NG9 欧文フォント
Private Const LINE_SPACING As Single = 1.25     ' E.8 行間 1.2-1.3 の中央
Private Const GAP_WIDTH As Long = 90            ' F.15 要素の間隔 90%

' グラフの種類・軸・ラベル位置は、環境によって名前付き定数が使えない
' ことがあるため、数値で持つ (XlChartType / XlAxisType / XlDataLabelPosition)
Private Const CT_COL_CLUSTERED As Long = 51     ' xlColumnClustered
Private Const CT_COL_STACKED As Long = 52       ' xlColumnStacked
Private Const CT_COL_STACKED100 As Long = 53    ' xlColumnStacked100
Private Const CT_BAR_CLUSTERED As Long = 57     ' xlBarClustered
Private Const CT_BAR_STACKED As Long = 58       ' xlBarStacked
Private Const CT_BAR_STACKED100 As Long = 59    ' xlBarStacked100
Private Const AXIS_VALUE As Long = 2            ' xlValue
Private Const LBL_INSIDE_END As Long = 3        ' xlLabelPositionInsideEnd

' ---------------------------------------------------------------------
' まとめ実行: 行間 + フォント + 句点 + 下線 + 単位スペース + グラフ整形
' ---------------------------------------------------------------------
Public Sub ApplyAllFormatting()
    If MsgBox("アクティブな資料全体に整形を適用します。保存は済んでいますか?", _
              vbYesNo + vbQuestion, "PptxRules") <> vbYes Then Exit Sub
    ApplyLineSpacing
    UnifyFonts
    RemoveBulletPeriods
    RemoveUnderlines
    FixUnitSpacing
    FormatCharts
    MsgBox "整形が終わりました。", vbInformation, "PptxRules"
End Sub

' ---------------------------------------------------------------------
' E.8 行間を 1.2-1.3 (既定 1.25) に統一する
' ---------------------------------------------------------------------
Public Sub ApplyLineSpacing()
    Dim sld As Slide, shp As Shape
    For Each sld In ActivePresentation.Slides
        For Each shp In AllShapes(sld)
            If shp.HasTextFrame = msoTrue Then
                If shp.TextFrame.HasText = msoTrue Then
                    With shp.TextFrame.TextRange.ParagraphFormat
                        .LineRuleWithin = msoTrue
                        .SpaceWithin = LINE_SPACING
                    End With
                End If
            End If
        Next shp
    Next sld
End Sub

' ---------------------------------------------------------------------
' E.5/E.6/NG9 和文・欧文フォントを統一する
' ---------------------------------------------------------------------
Public Sub UnifyFonts()
    Dim sld As Slide, shp As Shape
    For Each sld In ActivePresentation.Slides
        For Each shp In AllShapes(sld)
            If shp.HasTextFrame = msoTrue Then
                If shp.TextFrame.HasText = msoTrue Then
                    With shp.TextFrame.TextRange.Font
                        .NameFarEast = FONT_JP
                        .Name = FONT_EN
                    End With
                End If
            End If
            If shp.HasTable = msoTrue Then FormatTableText shp.Table
            If shp.HasChart = msoTrue Then
                ' グラフ側のフォントには和文専用の指定項目がないため、
                ' フォント名だけを和文フォントに寄せる (数字も游ゴシックで揃う)
                On Error Resume Next
                shp.Chart.ChartArea.Font.Name = FONT_JP
                On Error GoTo 0
            End If
        Next shp
    Next sld
End Sub

' ---------------------------------------------------------------------
' C.1 箇条書きの文末の句点「。」を除去する
' ---------------------------------------------------------------------
Public Sub RemoveBulletPeriods()
    Dim sld As Slide, shp As Shape, i As Long
    Dim para As TextRange, t As String
    For Each sld In ActivePresentation.Slides
        For Each shp In AllShapes(sld)
            If shp.HasTextFrame = msoTrue Then
                If shp.TextFrame.HasText = msoTrue Then
                    For i = 1 To shp.TextFrame.TextRange.Paragraphs.Count
                        Set para = shp.TextFrame.TextRange.Paragraphs(i)
                        t = para.Text
                        t = Replace(t, vbCr, "")
                        If Len(t) > 1 And Right(t, 1) = "。" Then
                            para.Text = Left(t, Len(t) - 1)
                        End If
                    Next i
                End If
            End If
        Next shp
    Next sld
End Sub

' ---------------------------------------------------------------------
' D.6 強調のための下線を除去する
' ---------------------------------------------------------------------
Public Sub RemoveUnderlines()
    Dim sld As Slide, shp As Shape
    For Each sld In ActivePresentation.Slides
        For Each shp In AllShapes(sld)
            If shp.HasTextFrame = msoTrue Then
                If shp.TextFrame.HasText = msoTrue Then
                    shp.TextFrame.TextRange.Font.Underline = msoFalse
                End If
            End If
        Next shp
    Next sld
End Sub

' ---------------------------------------------------------------------
' H.1 数値と単位の間に半角スペースを入れる (例: 30kg -> 30 kg)
'     対象は lint_deck.py と同じ物理単位のみ。円・人・% など付けない
'     慣習のものは対象外 (入れてはいけないので広げない)。
' ---------------------------------------------------------------------
Public Sub FixUnitSpacing()
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.Pattern = "([0-9])(kg|mg|ml|mL|cm|mm|km|g|m)(?![a-zA-Z])"
    Dim sld As Slide, shp As Shape, i As Long
    Dim para As TextRange
    For Each sld In ActivePresentation.Slides
        For Each shp In AllShapes(sld)
            If shp.HasTextFrame = msoTrue Then
                If shp.TextFrame.HasText = msoTrue Then
                    For i = 1 To shp.TextFrame.TextRange.Paragraphs.Count
                        Set para = shp.TextFrame.TextRange.Paragraphs(i)
                        If re.Test(para.Text) Then
                            para.Text = re.Replace(para.Text, "$1 $2")
                        End If
                    Next i
                End If
            End If
        Next shp
    Next sld
End Sub

' ---------------------------------------------------------------------
' F節 グラフの一括整形
'   - グラフタイトルを消す (F.2 主張はスライドタイトルで言う)
'   - 値軸の目盛線を消す (F.5/NG6)
'   - 値軸の表示形式: 桁区切り #,##0。100%積み上げは 0% (F.15)
'   - 棒系: 要素の間隔 90%。積み上げは重なり 100% (F.15)
'   - 積み上げ棒: 内訳データラベルを棒の中に白 11pt で表示 (F.15)
'   - 値軸は 0 から始める (F.6)。ただし積み上げ・折れ線等は触らない
' ---------------------------------------------------------------------
Public Sub FormatCharts()
    Dim sld As Slide, shp As Shape
    For Each sld In ActivePresentation.Slides
        For Each shp In AllShapes(sld)
            If shp.HasChart = msoTrue Then FormatOneChart shp.Chart
        Next shp
    Next sld
End Sub

Private Sub FormatOneChart(ByVal cht As Chart)
    On Error Resume Next
    Dim isPercentStack As Boolean, isStacked As Boolean, isBar As Boolean
    isPercentStack = (cht.ChartType = CT_COL_STACKED100) Or (cht.ChartType = CT_BAR_STACKED100)
    isStacked = isPercentStack Or (cht.ChartType = CT_COL_STACKED) Or (cht.ChartType = CT_BAR_STACKED)
    isBar = isStacked Or (cht.ChartType = CT_COL_CLUSTERED) Or (cht.ChartType = CT_BAR_CLUSTERED)

    cht.HasTitle = False

    With cht.Axes(AXIS_VALUE)
        .HasMajorGridlines = False
        If isPercentStack Then
            .TickLabels.NumberFormat = "0%"
        Else
            .TickLabels.NumberFormat = "#,##0"
        End If
        If isBar Then .MinimumScale = 0
    End With

    If isBar Then
        With cht.ChartGroups(1)
            .GapWidth = GAP_WIDTH
            If isStacked Then .Overlap = 100
        End With
    End If

    If isStacked Then
        ' 系列を For Each で回すと実行時エラー13 (型が一致しません) に
        ' なる環境があるため、番号で回す (2026-12-21 実機で確認)
        Dim ser As Series, si As Long
        For si = 1 To cht.SeriesCollection.Count
            Set ser = cht.SeriesCollection(si)
            ser.HasDataLabels = True
            With ser.DataLabels
                ' HasDataLabels だけでは値表示が有効にならない環境があるため明示する
                .ShowValue = True
                .ShowCategoryName = False
                .ShowSeriesName = False
                .ShowPercentage = False
                .Position = LBL_INSIDE_END
                If isPercentStack Then
                    .NumberFormat = "0%"
                Else
                    .NumberFormat = "#,##0"
                End If
                .Font.Size = 11
                .Font.Color.RGB = RGB(255, 255, 255)
            End With
        Next si
    End If
    On Error GoTo 0
End Sub

' ---------------------------------------------------------------------
' I節 スライド骨格のスタンプ: 左下にフッター文、右下にページ番号
'     既に同じ位置へ置いたスタンプがある場合は追加しない (名前で判定)
' ---------------------------------------------------------------------
Public Sub StampFooter()
    Dim footerText As String
    footerText = InputBox("左下に置くフッター文 (資料名など)", "PptxRules", "")
    If Len(footerText) = 0 Then Exit Sub
    Dim swPt As Single, shPt As Single   ' スライドサイズ (pt)
    swPt = ActivePresentation.PageSetup.SlideWidth
    shPt = ActivePresentation.PageSetup.SlideHeight
    Dim sld As Slide, tb As Shape, page As Long
    page = 0
    For Each sld In ActivePresentation.Slides
        page = page + 1
        If Not HasShapeNamed(sld, "PptxRulesFooter") Then
            Set tb = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, _
                     0.6 * 72, shPt - 0.42 * 72, 8 * 72, 0.3 * 72)
            tb.Name = "PptxRulesFooter"
            With tb.TextFrame.TextRange
                .Text = footerText
                .Font.Size = 10
                .Font.NameFarEast = FONT_JP
                .Font.Name = FONT_EN
                .Font.Color.RGB = RGB(&H5A, &H6B, &H7A)
            End With
        End If
        If Not HasShapeNamed(sld, "PptxRulesPage") Then
            Set tb = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, _
                     swPt - 1.2 * 72, shPt - 0.42 * 72, 0.6 * 72, 0.3 * 72)
            tb.Name = "PptxRulesPage"
            With tb.TextFrame.TextRange
                .Text = CStr(page)
                .Font.Size = 10
                .Font.NameFarEast = FONT_JP
                .Font.Name = FONT_EN
                .Font.Color.RGB = RGB(&H5A, &H6B, &H7A)
                .ParagraphFormat.Alignment = ppAlignRight
            End With
        End If
    Next sld
End Sub

' ---------------------------------------------------------------------
' 切り分け用: 2枚目の1つ目の図形 (積み上げ棒) をグラフとみなし、
' 種類と系列数を表示して全系列にデータラベルを付けてみる (動作確認用)
' ---------------------------------------------------------------------
Public Sub TestLabels()
    Dim cht As Chart
    Set cht = ActivePresentation.Slides(2).Shapes(1).Chart
    MsgBox "ChartType=" & cht.ChartType & " / 系列数=" & cht.SeriesCollection.Count
    Dim ser As Series, si As Long
    For si = 1 To cht.SeriesCollection.Count
        Set ser = cht.SeriesCollection(si)
        ser.HasDataLabels = True
        ser.DataLabels.ShowValue = True
    Next si
    MsgBox "ラベル表示を設定しました"
End Sub

' ---------------------------------------------------------------------
' 切り分け用: 1枚目の「高さは120cmです」の段落に対して、単位スペースの
' 正規表現がどう判定するかをメッセージで表示する (動作確認用)
' ---------------------------------------------------------------------
Public Sub TestUnit()
    Dim para As TextRange
    Set para = ActivePresentation.Slides(1).Shapes(1).TextFrame.TextRange.Paragraphs(5)
    Dim t As String: t = para.Text
    Dim re As Object: Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.Pattern = "([0-9])(kg|mg|ml|mL|cm|mm|km|g|m)(?![a-zA-Z])"
    MsgBox "text=[" & t & "] len=" & Len(t) & " test=" & re.Test(t) & _
           " -> [" & re.Replace(t, "$1 $2") & "]"
End Sub

' ---------------------------------------------------------------------
' 共通: グループ図形の中まで再帰で拾う
' ---------------------------------------------------------------------
Private Function AllShapes(ByVal sld As Slide) As Collection
    Dim col As New Collection
    Dim shp As Shape
    For Each shp In sld.Shapes
        CollectShape shp, col
    Next shp
    Set AllShapes = col
End Function

Private Sub CollectShape(ByVal shp As Shape, ByVal col As Collection)
    If shp.Type = msoGroup Then
        Dim child As Shape
        For Each child In shp.GroupItems
            CollectShape child, col
        Next child
    Else
        col.Add shp
    End If
End Sub

Private Function HasShapeNamed(ByVal sld As Slide, ByVal nm As String) As Boolean
    Dim shp As Shape
    For Each shp In sld.Shapes
        If shp.Name = nm Then HasShapeNamed = True: Exit Function
    Next shp
    HasShapeNamed = False
End Function

Private Sub FormatTableText(ByVal tbl As Table)
    Dim r As Long, c As Long
    For r = 1 To tbl.Rows.Count
        For c = 1 To tbl.Columns.Count
            With tbl.Cell(r, c).Shape.TextFrame.TextRange.Font
                .NameFarEast = FONT_JP
                .Name = FONT_EN
            End With
        Next c
    Next r
End Sub
