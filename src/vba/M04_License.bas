Attribute VB_Name = "M04_License"
Option Explicit
'==============================================================================
' ライセンス過不足集計とサマリ作成
'   OUT_ライセンス過不足 と OUT_サマリ は「数式」で作成するため、
'   IN_シートや担当者コメントを修正すると自動で再計算されます。
'==============================================================================

Private Const SURPLUS_RATE As Double = 0.2   ' 未使用数が保有数のこの割合以上なら「余剰」
Private Const LIC_COLS As Long = 8

'------------------------------------------------------------------------------
' ライセンス過不足（IN_ライセンス契約 × IN_ソフト利用実績）
'   ※ baseDate は互換のため受け取るのみ（満了までの日数は表紙の基準日セルを数式で参照）
'------------------------------------------------------------------------------
Public Sub AggregateLicenses(ByVal baseDate As Date)
    Dim ws As Worksheet
    Dim n As Long, lastR As Long, nShort As Long, r As Long
    Dim L As String, U As String, B As String

    Set ws = LicenseSheet()
    ClearBody ws, LIC_COLS
    n = DataCount(SH_LIC)

    L = "'" & SH_LIC & "'!"
    U = "'" & SH_USE & "'!"
    B = "'" & SH_COVER & "'!" & ThisWorkbook.Worksheets(SH_COVER).Range(BASE_DATE_CELL).Address

    If n > 0 Then
        lastR = FIRST_ROW + n - 1
        With ws
            ' 1行ずつ数式を設定（A列は参照先が空でも 0 を返す形にし、件数が減った再実行時も
            ' LastRow で旧行まで消去できるようにする）
            For r = FIRST_ROW To lastR
                .Cells(r, 1).Formula = "=INDEX(" & L & "$A:$A,ROW())"
                .Cells(r, 2).Formula = "=N(INDEX(" & L & "$B:$B,ROW()))"
                .Cells(r, 3).Formula = "=COUNTIF(" & U & "$B:$B,A" & r & ")"
                .Cells(r, 4).Formula = "=B" & r & "-C" & r
                .Cells(r, 5).Formula = "=IF(D" & r & "<0,""不足"",IF(AND(B" & r & ">0,D" & r & ">=B" & r & _
                                       "*" & Trim$(Str$(SURPLUS_RATE)) & "),""余剰"",""適正""))"
                .Cells(r, 6).Formula = "=IF(INDEX(" & L & "$D:$D,ROW())="""",""-"",INDEX(" & L & "$D:$D,ROW()))"
                .Cells(r, 7).Formula = "=IF(F" & r & "=""-"",""-"",F" & r & "-" & B & ")"
                .Cells(r, 8).Formula = "=IF(D" & r & "<0,-D" & r & "*N(INDEX(" & L & "$C:$C,ROW())),0)"
            Next r

            FormatBody .Range(.Cells(FIRST_ROW, 1), .Cells(lastR, LIC_COLS))
            .Range("B" & FIRST_ROW & ":D" & lastR).NumberFormat = "#,##0"
            .Range("E" & FIRST_ROW & ":E" & lastR).HorizontalAlignment = xlCenter
            .Range("F" & FIRST_ROW & ":F" & lastR).NumberFormat = "yyyy/mm/dd"
            .Range("F" & FIRST_ROW & ":F" & lastR).HorizontalAlignment = xlRight
            .Range("G" & FIRST_ROW & ":G" & lastR).NumberFormat = "#,##0"
            .Range("G" & FIRST_ROW & ":G" & lastR).HorizontalAlignment = xlRight
            .Range("H" & FIRST_ROW & ":H" & lastR).NumberFormat = "#,##0"
        End With
        Application.Calculate
        nShort = Application.WorksheetFunction.CountIf(ws.Range("E" & FIRST_ROW & ":E" & lastR), "不足")
        RefreshFilter ws, LIC_COLS
    End If

    WriteLog "AggregateLicenses", "完了", "対象ソフト=" & n & "件 / 不足=" & nShort & "件"
End Sub

'------------------------------------------------------------------------------
' 課長報告用サマリ（数式で集計）
'------------------------------------------------------------------------------
Public Sub BuildSummary(ByVal baseDate As Date)
    Dim ws As Worksheet
    Dim r As Long, rTotal As Long, rReq As Long
    Dim R5 As String, LR5 As String
    Dim cats As Variant, i As Long

    Set ws = SummarySheet()
    ClearBody ws, 3
    ws.Range("A2").Value = "棚卸基準日：" & Format$(baseDate, "yyyy/mm/dd")

    R5 = "'" & SH_RESULT & "'!"
    LR5 = "'" & SH_LICOUT & "'!"

    r = FIRST_ROW
    rTotal = r
    PutRow ws, r, "照合対象（台数）", "=COUNTA(" & R5 & "$A$" & FIRST_ROW & ":$A$5000)", "資産台帳の全台＋台帳未登録機器", True
    PutRow ws, r, "正常", "=COUNTIF(" & R5 & "$I$" & FIRST_ROW & ":$I$5000,""正常"")", "", False
    rReq = r
    PutRow ws, r, "対応要", "=COUNTIF(" & R5 & "$J$" & FIRST_ROW & ":$J$5000,""要"")", "OUT_照合結果で「要」の件数", True
    PutRow ws, r, "対応要の比率", "=IF(B" & rTotal & "=0,0,B" & rReq & "/B" & rTotal & ")", "", False
    ws.Range("B" & (r - 1)).NumberFormat = "0.0%"

    cats = Array("退職者割当", "休職者割当", "拠点不一致", "未検出", "長期未通信", _
                 "使用者不一致", "リース満了間近", "台帳未登録機器")
    For i = LBound(cats) To UBound(cats)
        PutRow ws, r, "　" & cats(i), "=COUNTIF(" & R5 & "$I$" & FIRST_ROW & ":$I$5000,""*" & cats(i) & "*"")", _
               "1台に複数の区分が付く場合あり", False
    Next i

    PutRow ws, r, "優先度「高」", "=COUNTIF(" & R5 & "$L$" & FIRST_ROW & ":$L$5000,""高"")", "退職者割当・未検出・台帳未登録機器を含む", True
    PutRow ws, r, "ライセンス不足ソフト数", "=COUNTIF(" & LR5 & "$E$" & FIRST_ROW & ":$E$500,""不足"")", "OUT_ライセンス過不足で「不足」の件数", True
    PutRow ws, r, "ライセンス追加費用の目安(円)", "=SUM(" & LR5 & "$H$" & FIRST_ROW & ":$H$500)", "不足数×単価の合計", True
    ws.Range("B" & (r - 1)).NumberFormat = "#,##0"

    FormatBody ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(r - 1, 3))
    ws.Range(ws.Cells(FIRST_ROW, 2), ws.Cells(r - 1, 2)).HorizontalAlignment = xlRight
    Application.Calculate

    WriteLog "BuildSummary", "完了", "対応要=" & ws.Range("B" & rReq).Value & "件"
End Sub

'------------------------------------------------------------------------------
' 集計表の1行（ラベル・数式・備考）を書き込み、行番号を進める
'------------------------------------------------------------------------------
Private Sub PutRow(ByVal ws As Worksheet, ByRef r As Long, ByVal label As String, _
                   ByVal fml As String, ByVal note As String, ByVal isBold As Boolean)
    ws.Cells(r, 1).Value = label
    ws.Cells(r, 2).Formula = fml
    ws.Cells(r, 3).Value = note
    ws.Cells(r, 1).Font.Bold = isBold
    r = r + 1
End Sub
