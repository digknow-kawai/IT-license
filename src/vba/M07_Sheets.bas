Attribute VB_Name = "M07_Sheets"
Option Explicit
'==============================================================================
' 出力シートの自動生成
'   対象シートがなければ、見出し・列幅・書式を設定して新規作成します。
'   既存シートはそのまま使用します（データ行のクリアは各処理側で行う）。
'==============================================================================

Public Function ResultSheet() As Worksheet
    Set ResultSheet = EnsureSheet(SH_RESULT, _
        "OUT_照合結果（① で自動生成）", _
        "黄色の「担当者コメント」は手入力欄です。「除外」で始まる行は確認依頼の対象外になります。①を再実行してもコメントは引き継がれます。", _
        Array("資産番号", "シリアル", "使用者社員番号", "使用者氏名", "所属", "拠点", _
              "検出ホスト名", "最終通信日", "判定（差異区分）", "対応要否", "対応案", "優先度", "担当者コメント"), _
        Array(11, 14, 11, 12, 22, 10, 14, 11, 26, 7, 46, 7, 28), _
        RGB(112, 173, 71))
End Function

Public Function LicenseSheet() As Worksheet
    Set LicenseSheet = EnsureSheet(SH_LICOUT, _
        "OUT_ライセンス過不足（① で自動生成・数式で集計）", _
        "余剰＝保有数の20%以上が未使用（仮置き基準）。保有数・契約満了日・単価は IN_ライセンス契約、利用数は IN_ソフト利用実績 を参照。", _
        Array("ソフトウェア名", "保有数", "利用数", "過不足", "判定", "契約満了日", "満了まで(日)", "不足時の追加費用目安(円)"), _
        Array(32, 9, 9, 9, 10, 12, 12, 22), _
        RGB(112, 173, 71))
End Function

Public Function RequestSheet() As Worksheet
    Set RequestSheet = EnsureSheet(SH_REQ, _
        "OUT_部門別確認依頼（② で自動生成）", _
        "所属長へ送付し、黄色の回答欄（部門回答・回答日）の記入を依頼してください。", _
        Array("所属", "資産番号", "使用者氏名", "確認事項", "依頼内容", "回答期限", "部門回答", "回答日"), _
        Array(30, 10, 13, 26, 36, 12, 24, 12), _
        RGB(112, 173, 71))
End Function

Public Function SummarySheet() As Worksheet
    Set SummarySheet = EnsureSheet(SH_SUMMARY, _
        "OUT_サマリ（① で自動生成・課長報告用）", _
        "", _
        Array("差異区分", "件数", "備考"), _
        Array(30, 12, 32), _
        RGB(112, 173, 71))
End Function

Public Function LogSheet() As Worksheet
    Set LogSheet = EnsureSheet(SH_LOG, _
        "LOG_実行ログ（自動生成・自動追記）", _
        "", _
        Array("日時", "実行者", "処理", "結果", "メッセージ"), _
        Array(18, 14, 22, 10, 70), _
        RGB(165, 165, 165))
End Function

'------------------------------------------------------------------------------
' ThisWorkbook に指定名のワークシートがあるか
'------------------------------------------------------------------------------
Public Function SheetExists(ByVal nm As String) As Boolean
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name = nm Then
            SheetExists = True
            Exit Function
        End If
    Next ws
End Function

'------------------------------------------------------------------------------
' シートがなければ作成して初期設定し、あれば既存シートを返す
'------------------------------------------------------------------------------
Private Function EnsureSheet(ByVal nm As String, ByVal ttl As String, ByVal subTtl As String, _
                             ByVal headers As Variant, ByVal widths As Variant, _
                             ByVal tabColor As Long) As Worksheet
    Dim ws As Worksheet
    Dim nC As Long, i As Long
    Dim hdr As Range
    Dim prevSheet As Object

    If SheetExists(nm) Then
        Set EnsureSheet = ThisWorkbook.Worksheets(nm)
        Exit Function
    End If

    Set prevSheet = ActiveSheet
    If nm <> SH_LOG And SheetExists(SH_LOG) Then
        Set ws = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(SH_LOG))   ' ログは常に末尾
    Else
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    End If
    ws.Name = nm

    nC = UBound(headers) - LBound(headers) + 1
    ws.Range("A1").Value = ttl
    ws.Range("A2").Value = subTtl
    Set hdr = ws.Cells(HEADER_ROW, 1).Resize(1, nC)
    hdr.Value = headers

    On Error Resume Next
    ws.Cells.Font.Name = "Meiryo UI"
    ws.Cells.Font.Size = 10
    ws.Tab.Color = tabColor
    With ws.Range("A1").Font
        .Size = 14
        .Bold = True
        .Color = RGB(31, 78, 121)
    End With
    With ws.Range("A2").Font
        .Size = 9
        .Color = RGB(89, 89, 89)
    End With
    With hdr
        .Interior.Color = IIf(nm = SH_LOG, RGB(165, 165, 165), RGB(112, 173, 71))
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(191, 191, 191)
    End With
    ws.Rows(HEADER_ROW).RowHeight = 30
    For i = 0 To nC - 1
        ws.Columns(i + 1).ColumnWidth = widths(LBound(widths) + i)
    Next i
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.FreezePanes = False
    ws.Cells(FIRST_ROW, 1).Select
    ActiveWindow.FreezePanes = True
    hdr.AutoFilter
    prevSheet.Activate
    On Error GoTo 0

    If nm <> SH_LOG Then WriteLog "EnsureSheet", "作成", "シート「" & nm & "」を新規作成"
    Set EnsureSheet = ws
End Function

'------------------------------------------------------------------------------
' 見出し行～データ最終行にオートフィルターを掛け直す（データ書込後に呼び出し）
'------------------------------------------------------------------------------
Public Sub RefreshFilter(ByVal ws As Worksheet, ByVal nCols As Long)
    Dim lr As Long
    On Error Resume Next
    lr = LastRow(ws)
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Range(ws.Cells(HEADER_ROW, 1), ws.Cells(lr, nCols)).AutoFilter
End Sub
