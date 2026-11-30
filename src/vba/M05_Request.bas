Attribute VB_Name = "M05_Request"
Option Explicit
'==============================================================================
' 部門別確認依頼の作成
'   OUT_照合結果 のうち対応要否が「要」の行を対象とし、担当者コメントが「除外」で
'   始まる行を除いたうえで、所属順に OUT_部門別確認依頼 へ出力します。
'==============================================================================

Private Const REQ_COLS As Long = 8          ' 出力列数
Private Const ANSWER_BIZDAYS As Long = 10   ' 回答期限（基準日からの営業日数・土日除く）

'------------------------------------------------------------------------------
' 確認依頼を作成し、出力件数を返す
'------------------------------------------------------------------------------
Public Function ExportDeptRequests(ByVal baseDate As Date) As Long
    Dim ws As Worksheet
    Dim res As Variant
    Dim idx() As Long
    Dim nR As Long, cnt As Long, r As Long, i As Long, j As Long, t As Long
    Dim key As String
    Dim due As Date
    Dim outArr() As Variant
    Dim rng As Range

    Set ws = RequestSheet()
    res = ReadBlock(ThisWorkbook.Worksheets(SH_RESULT), 13)
    nR = RowsOf(res)

    ' 抽出：10列目＝「要」かつ 13列目（担当者コメント）が「除外」で始まらない
    ReDim idx(1 To IIf(nR > 0, nR, 1))
    For r = 1 To nR
        If CStr(res(r, 10)) = "要" And Left$(Trim$(CStr(res(r, 13))), 2) <> "除外" Then
            cnt = cnt + 1
            idx(cnt) = r
        End If
    Next r

    ' 並べ替え：所属｜資産番号 の昇順（件数が少ない前提で挿入ソート）
    For i = 2 To cnt
        t = idx(i)
        key = SortKey(res, t)
        j = i - 1
        Do While j >= 1
            If SortKey(res, idx(j)) <= key Then Exit Do
            idx(j + 1) = idx(j)
            j = j - 1
        Loop
        idx(j + 1) = t
    Next i

    due = AddBizDays(baseDate, ANSWER_BIZDAYS)
    ClearBody ws, REQ_COLS

    If cnt > 0 Then
        ReDim outArr(1 To cnt, 1 To REQ_COLS)
        For i = 1 To cnt
            r = idx(i)
            If Len(CStr(res(r, 5))) > 0 Then outArr(i, 1) = res(r, 5) Else outArr(i, 1) = "(所属不明)"
            outArr(i, 2) = res(r, 1)     ' 資産番号
            outArr(i, 3) = res(r, 4)     ' 使用者氏名
            outArr(i, 4) = res(r, 9)     ' 確認事項（判定）
            outArr(i, 5) = res(r, 11)    ' 依頼内容（対応案）
            outArr(i, 6) = due           ' 回答期限
        Next i
        Set rng = ws.Cells(FIRST_ROW, 1).Resize(cnt, REQ_COLS)
        rng.Value = outArr
        FormatBody rng
        rng.Columns(6).NumberFormat = "yyyy/mm/dd"
        rng.Columns(8).NumberFormat = "yyyy/mm/dd"
        rng.Columns(7).Resize(, 2).Interior.Color = RGB(255, 242, 204)   ' 部門回答・回答日（記入欄）
        RefreshFilter ws, REQ_COLS
    End If

    WriteLog "ExportDeptRequests", "完了", "依頼=" & cnt & "件 / 回答期限=" & Format$(due, "yyyy/mm/dd")
    ExportDeptRequests = cnt
End Function

'------------------------------------------------------------------------------
' 並べ替えキー：所属（空なら「(所属不明)」）｜資産番号
'------------------------------------------------------------------------------
Private Function SortKey(ByRef res As Variant, ByVal r As Long) As String
    If Len(CStr(res(r, 5))) > 0 Then
        SortKey = CStr(res(r, 5)) & "|" & CStr(res(r, 1))
    Else
        SortKey = "(所属不明)" & "|" & CStr(res(r, 1))
    End If
End Function

'------------------------------------------------------------------------------
' 土日を除いて days 営業日進めた日付（祝日は考慮しない）
'------------------------------------------------------------------------------
Private Function AddBizDays(ByVal d As Date, ByVal days As Long) As Date
    Dim cnt As Long
    Do While cnt < days
        d = d + 1
        If Weekday(d, vbMonday) <= 5 Then cnt = cnt + 1
    Loop
    AddBizDays = d
End Function
