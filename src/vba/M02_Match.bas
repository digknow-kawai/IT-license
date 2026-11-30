Attribute VB_Name = "M02_Match"
Option Explicit
'==============================================================================
' 照合・差異判定
'   資産台帳を起点に、インベントリ（シリアル）と人事マスタ（社員番号）を突き合わせ、
'   差異区分・優先度・対応案を OUT_照合結果 に出力します。
'==============================================================================

'--- 判定基準 -----------------------------------------------------------------
Private Const DAYS_NO_CONTACT As Long = 60   ' 長期未通信とみなす日数（超過）
Private Const DAYS_LEASE_WARN As Long = 90   ' リース満了間近とみなす日数（以下）
Private Const RESULT_COLS As Long = 13       ' 照合結果の列数

'--- IN_人事マスタ の列 ---------------------------------------------------------
Private Const HR_COLS As Long = 5
Private Const HR_ID As Long = 1        ' 社員番号
Private Const HR_NAME As Long = 2      ' 氏名
Private Const HR_DEPT As Long = 3      ' 所属
Private Const HR_SITE As Long = 4      ' 拠点
Private Const HR_STATUS As Long = 5    ' 在籍区分（在籍／休職／退職）

'--- IN_資産台帳 の列 ---------------------------------------------------------
Private Const AS_COLS As Long = 8
Private Const AS_NO As Long = 1        ' 資産番号
Private Const AS_KUBUN As Long = 4     ' 利用区分（貸与／予備）
Private Const AS_SERIAL As Long = 5    ' シリアル
Private Const AS_USER As Long = 6      ' 使用者社員番号
Private Const AS_SITE As Long = 7      ' 設置拠点
Private Const AS_LEASE As Long = 8     ' リース満了日

'--- IN_インベントリ の列 -------------------------------------------------------
Private Const IV_COLS As Long = 4
Private Const IV_HOST As Long = 1      ' ホスト名
Private Const IV_SERIAL As Long = 2    ' シリアル
Private Const IV_USER As Long = 3      ' ログオンユーザー（社員番号）
Private Const IV_LAST As Long = 4      ' 最終通信日

'------------------------------------------------------------------------------
' 照合・判定のメイン
'------------------------------------------------------------------------------
Public Sub MatchAndJudge(ByVal baseDate As Date)
    Dim wsR As Worksheet
    Dim hr As Variant, asset As Variant, inv As Variant, cm As Variant
    Dim cHR As New Collection, cAsset As New Collection, cInv As New Collection
    Dim cCmt As New Collection, cSeen As New Collection
    Dim nA As Long, nI As Long, n As Long, nReq As Long
    Dim i As Long, k As Long, h As Long, j As Long, lr As Long
    Dim outArr() As Variant
    Dim flags As String, acts As String, isHigh As Boolean
    Dim serial As String, uid As String, invUser As String
    Dim d As Date, v As Variant
    Dim aSite As String, hSite As String

    Set wsR = ResultSheet()
    hr = ReadBlock(ThisWorkbook.Worksheets(SH_HR), HR_COLS)
    asset = ReadBlock(ThisWorkbook.Worksheets(SH_ASSET), AS_COLS)
    inv = ReadBlock(ThisWorkbook.Worksheets(SH_INV), IV_COLS)
    BuildIndex cHR, hr, HR_ID
    BuildIndex cAsset, asset, AS_SERIAL
    BuildIndex cInv, inv, IV_SERIAL

    ' 既存の担当者コメントを「資産番号|シリアル」キーで退避
    lr = LastRow(wsR)
    If lr >= FIRST_ROW Then
        cm = wsR.Range(wsR.Cells(FIRST_ROW, 1), wsR.Cells(lr, RESULT_COLS)).Value
        For i = 1 To UBound(cm, 1)
            If Len(CStr(cm(i, 13))) > 0 Then
                AddKey cCmt, CStr(cm(i, 1)) & "|" & CStr(cm(i, 2)), cm(i, 13)
            End If
        Next i
    End If

    nA = RowsOf(asset)
    nI = RowsOf(inv)
    ReDim outArr(1 To IIf(nA + nI > 0, nA + nI, 1), 1 To RESULT_COLS)

    '--- 資産台帳を起点とした照合 ---------------------------------------------
    For i = 1 To nA
        n = n + 1
        flags = "": acts = "": isHigh = False
        serial = CStr(asset(i, AS_SERIAL))
        uid = CStr(asset(i, AS_USER))
        aSite = CStr(asset(i, AS_SITE))

        outArr(n, 1) = asset(i, AS_NO)
        outArr(n, 2) = serial
        outArr(n, 3) = uid
        outArr(n, 6) = aSite

        ' 使用者の人事情報
        If TryIndex(cHR, uid, h) Then
            outArr(n, 4) = hr(h, HR_NAME)
            outArr(n, 5) = hr(h, HR_DEPT)
            hSite = CStr(hr(h, HR_SITE))
            If Len(hSite) > 0 Then outArr(n, 6) = hSite
            Select Case Trim$(CStr(hr(h, HR_STATUS)))
                Case "退職"
                    AddFlag flags, acts, "退職者割当", "退職者に割当中。機器を回収し、後任者への再割当または返却を手配"
                    isHigh = True
                Case "休職"
                    AddFlag flags, acts, "休職者割当", "休職者に割当中。保管状況を確認し、必要に応じて一時回収"
            End Select
            If Len(aSite) > 0 And Len(hSite) > 0 And aSite <> hSite Then
                AddFlag flags, acts, "拠点不一致", "台帳の設置拠点（" & aSite & "）と使用者の拠点（" & hSite & _
                        "）が異なる。実際の設置場所を確認し台帳を更新"
            End If
        End If

        ' インベントリ上の検出状況
        If TryIndex(cInv, serial, k) Then
            outArr(n, 7) = inv(k, IV_HOST)
            If ToDate(inv(k, IV_LAST), d) Then
                outArr(n, 8) = d
                If baseDate - d > DAYS_NO_CONTACT And Trim$(CStr(asset(i, AS_KUBUN))) <> "予備" Then
                    AddFlag flags, acts, "長期未通信", "最終通信から" & CLng(baseDate - d) & _
                            "日経過。所在と稼働状況を使用者に確認"
                End If
            End If
            invUser = CStr(inv(k, IV_USER))
            If Len(invUser) > 0 And invUser <> uid Then
                AddFlag flags, acts, "使用者不一致", "実ログオンユーザー（" & invUser & _
                        "）が台帳の使用者と異なる。実使用者を確認し台帳を更新"
            End If
        Else
            AddFlag flags, acts, "未検出", "インベントリで未検出。現物の所在を確認（紛失・未起動・エージェント未導入の可能性）"
            isHigh = True
        End If

        ' リース満了間近
        If ToDate(asset(i, AS_LEASE), d) Then
            If d - baseDate <= DAYS_LEASE_WARN Then
                AddFlag flags, acts, "リース満了間近", "リース満了日 " & Format$(d, "yyyy/mm/dd") & _
                        "。返却・再リース・入替を手配"
            End If
        End If

        If Len(flags) = 0 Then
            outArr(n, 9) = "正常"
            outArr(n, 10) = "不要"
        Else
            outArr(n, 9) = flags
            outArr(n, 10) = "要"
            outArr(n, 11) = acts
            outArr(n, 12) = IIf(isHigh, "高", "中")
            nReq = nReq + 1
        End If

        If TryValue(cCmt, CStr(outArr(n, 1)) & "|" & serial, v) Then outArr(n, 13) = v
    Next i

    '--- インベントリにのみ存在する機器（台帳未登録） ---------------------------
    For k = 1 To nI
        serial = CStr(inv(k, IV_SERIAL))
        If Len(serial) > 0 Then
            If Not TryIndex(cAsset, serial, j) And Not TryIndex(cSeen, serial, j) Then
                AddKey cSeen, serial, k
                n = n + 1
                invUser = CStr(inv(k, IV_USER))
                outArr(n, 1) = "(未登録)"
                outArr(n, 2) = serial
                outArr(n, 3) = invUser
                If TryIndex(cHR, invUser, h) Then
                    outArr(n, 4) = hr(h, HR_NAME)
                    outArr(n, 5) = hr(h, HR_DEPT)
                    outArr(n, 6) = hr(h, HR_SITE)
                End If
                outArr(n, 7) = inv(k, IV_HOST)
                If ToDate(inv(k, IV_LAST), d) Then outArr(n, 8) = d
                outArr(n, 9) = "台帳未登録機器"
                outArr(n, 10) = "要"
                outArr(n, 11) = "資産台帳に未登録の機器を検出。正規の機器なら台帳へ登録、私物・不正機器なら撤去"
                outArr(n, 12) = "高"
                nReq = nReq + 1
                If TryValue(cCmt, "(未登録)|" & serial, v) Then outArr(n, 13) = v
            End If
        End If
    Next k

    WriteResult wsR, outArr, n
    WriteLog "MatchAndJudge", "完了", "出力=" & n & "件 / 対応要=" & nReq & "件"
End Sub

'------------------------------------------------------------------------------
' 照合結果の書き込みと書式設定
'------------------------------------------------------------------------------
Private Sub WriteResult(ByVal ws As Worksheet, outArr() As Variant, ByVal n As Long)
    Dim rng As Range
    Dim r As Long

    ClearBody ws, RESULT_COLS
    If n = 0 Then Exit Sub

    Set rng = ws.Cells(FIRST_ROW, 1).Resize(n, RESULT_COLS)
    rng.Columns(2).NumberFormat = "@"           ' シリアルを文字列のまま保持
    rng.Columns(3).NumberFormat = "@"
    rng.Value = outArr
    FormatBody rng
    rng.Columns(8).NumberFormat = "yyyy/mm/dd"
    rng.Columns(10).HorizontalAlignment = xlCenter
    rng.Columns(12).HorizontalAlignment = xlCenter
    rng.Columns(13).Interior.Color = RGB(255, 242, 204)    ' 担当者コメント（手入力欄）
    For r = 1 To n
        If CStr(outArr(r, 10)) = "要" Then
            rng.Cells(r, 9).Resize(1, 4).Interior.Color = RGB(252, 228, 214)
        End If
    Next r
    RefreshFilter ws, RESULT_COLS
End Sub

'------------------------------------------------------------------------------
' 値を日付として解釈できれば d に設定して True
'------------------------------------------------------------------------------
Private Function ToDate(ByVal v As Variant, ByRef d As Date) As Boolean
    If IsEmpty(v) Or IsError(v) Then Exit Function
    If VarType(v) = vbDate Then
        d = v
        ToDate = True
    ElseIf IsNumeric(v) Then
        If CDbl(v) > 0 Then
            d = CDate(CDbl(v))
            ToDate = True
        End If
    ElseIf IsDate(v) Then
        d = CDate(v)
        ToDate = True
    End If
End Function

'------------------------------------------------------------------------------
' FIRST_ROW 以降、1～nCols 列を配列で読み込む（データなしは1行の空配列）
'------------------------------------------------------------------------------
Public Function ReadBlock(ByVal ws As Worksheet, ByVal nCols As Long) As Variant
    Dim lr As Long
    Dim emptyArr() As Variant
    lr = LastRow(ws)
    If lr < FIRST_ROW Then
        ReDim emptyArr(1 To 1, 1 To nCols)
        ReadBlock = emptyArr
    Else
        ReadBlock = ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lr, nCols)).Value
    End If
End Function

'------------------------------------------------------------------------------
' 配列の行数（空データを表す1行配列は0）
'------------------------------------------------------------------------------
Public Function RowsOf(ByRef v As Variant) As Long
    RowsOf = UBound(v, 1)
    If RowsOf = 1 Then
        If IsEmpty(v(1, 1)) Then RowsOf = 0
    End If
End Function

'------------------------------------------------------------------------------
' 指定列をキー、行番号を値とする索引を作成（空キー・重複キーは登録しない）
'------------------------------------------------------------------------------
Private Sub BuildIndex(ByVal c As Collection, ByRef v As Variant, ByVal keyCol As Long)
    Dim r As Long
    For r = 1 To RowsOf(v)
        AddKey c, CStr(v(r, keyCol)), r
    Next r
End Sub

Private Sub AddKey(ByVal c As Collection, ByVal key As String, ByVal item As Variant)
    If Len(key) = 0 Then Exit Sub
    On Error Resume Next
    c.Add item, key
    On Error GoTo 0
End Sub

Private Function TryIndex(ByVal c As Collection, ByVal key As String, ByRef idx As Long) As Boolean
    Dim v As Variant
    If TryValue(c, key, v) Then
        idx = CLng(v)
        TryIndex = True
    End If
End Function

Private Function TryValue(ByVal c As Collection, ByVal key As String, ByRef v As Variant) As Boolean
    If Len(key) = 0 Then Exit Function
    On Error GoTo NotFound
    v = c.Item(key)
    TryValue = True
    Exit Function
NotFound:
    TryValue = False
End Function

'------------------------------------------------------------------------------
' 注意事項（ / 区切り）と対応案（；区切り）を同じ順序で追加
'------------------------------------------------------------------------------
Private Sub AddFlag(ByRef flags As String, ByRef acts As String, ByVal f As String, ByVal a As String)
    If Len(flags) = 0 Then flags = f Else flags = flags & " / " & f
    If Len(acts) = 0 Then acts = a Else acts = acts & "；" & a
End Sub

'------------------------------------------------------------------------------
' データ領域（FIRST_ROW～最終行、1～nCols 列）の値・塗り・罫線を消去
'------------------------------------------------------------------------------
Public Sub ClearBody(ByVal ws As Worksheet, ByVal nCols As Long)
    Dim lr As Long
    lr = LastRow(ws)
    If lr < FIRST_ROW Then Exit Sub
    With ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lr, nCols))
        .ClearContents
        .Interior.Pattern = xlNone
        .Borders.LineStyle = xlNone
    End With
End Sub

'------------------------------------------------------------------------------
' 表本文の共通書式（薄いグレー罫線・Meiryo UI・上揃え・折り返し）
'------------------------------------------------------------------------------
Public Sub FormatBody(ByVal rng As Range)
    With rng.Borders
        .LineStyle = xlContinuous
        .Color = RGB(191, 191, 191)
    End With
    rng.Font.Name = "Meiryo UI"
    rng.VerticalAlignment = xlTop
    rng.WrapText = True
End Sub
