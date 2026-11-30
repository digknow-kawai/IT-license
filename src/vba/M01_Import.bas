Attribute VB_Name = "M01_Import"
Option Explicit
'==============================================================================
' インプットExcelの取込と整形
'   インプット側は1行目、ツール側（IN_シート）は HEADER_ROW 行を見出しとして扱い、
'   列の位置ではなく「見出し名」で対応付けて取り込みます。
'   戻り値 True のときだけ、呼び出し元は後続の照合処理へ進みます。
'==============================================================================

'--- インプットExcel側のシート名（ツール側 IN_ シートと同じ順序） -------------
Private Const SRC_HR As String = "人事マスタ"
Private Const SRC_ASSET As String = "資産台帳"
Private Const SRC_INV As String = "インベントリ"
Private Const SRC_LIC As String = "ライセンス契約"
Private Const SRC_USE As String = "ソフト利用実績"

'------------------------------------------------------------------------------
' 取込と正規化。資産台帳にデータがあり、完了ログまで記録できたら True
'------------------------------------------------------------------------------
Public Function ImportAndNormalize(Optional ByVal silent As Boolean = False, _
                                   Optional ByVal inputPath As String = "") As Boolean
    Dim ans As Long
    Dim f As Variant
    Dim nSheets As Long
    Dim srcInfo As String

    If Len(inputPath) = 0 And Not silent Then
        ans = MsgBox("インプットExcelを取り込みますか？" & vbLf & vbLf & _
                     "[はい]　　　インプットExcelを選択して取り込む" & vbLf & _
                     "[いいえ]　　IN_シートの現在のデータをそのまま使う" & vbLf & _
                     "[キャンセル]　処理を中止する", _
                     vbYesNoCancel + vbQuestion, "① 照合を実行")
        If ans = vbCancel Then Exit Function
        If ans = vbYes Then
            f = Application.GetOpenFilename("Excelブック (*.xlsx;*.xlsm;*.xls),*.xlsx;*.xlsm;*.xls", , _
                                            "インプットExcelを選択")
            If VarType(f) = vbBoolean Then Exit Function   ' キャンセル
            inputPath = CStr(f)
        End If
    End If

    If Len(inputPath) > 0 Then
        nSheets = ImportWorkbook(inputPath)
        srcInfo = nSheets & "シート取込（" & FileNameOf(inputPath) & "）"
    Else
        srcInfo = "既存のIN_シートを使用"
    End If

    NormalizeIds

    If DataCount(SH_ASSET) = 0 Then
        Err.Raise ERR_BASE + 2, , "「" & SH_ASSET & "」にデータがありません。"
    End If

    WriteLog "ImportAndNormalize", "完了", srcInfo & _
             " / 人事=" & DataCount(SH_HR) & _
             " 資産台帳=" & DataCount(SH_ASSET) & _
             " インベントリ=" & DataCount(SH_INV) & _
             " 契約=" & DataCount(SH_LIC) & _
             " 利用実績=" & DataCount(SH_USE)
    ImportAndNormalize = True
End Function

'------------------------------------------------------------------------------
' 見出しを除く連続したデータ件数（1列目基準）
'------------------------------------------------------------------------------
Public Function DataCount(ByVal sheetName As String) As Long
    DataCount = LastRow(ThisWorkbook.Worksheets(sheetName)) - HEADER_ROW
End Function

'------------------------------------------------------------------------------
' インプットExcelから5シートを見出しで転記し、処理したシート数を返す
'------------------------------------------------------------------------------
Private Function ImportWorkbook(ByVal path As String) As Long
    Dim wb As Workbook
    Dim srcNames As Variant, dstNames As Variant
    Dim i As Long, n As Long
    Dim errNum As Long, errDesc As String

    srcNames = Array(SRC_HR, SRC_ASSET, SRC_INV, SRC_LIC, SRC_USE)
    dstNames = Array(SH_HR, SH_ASSET, SH_INV, SH_LIC, SH_USE)

    On Error GoTo EH
    Set wb = Workbooks.Open(path, 0, True)          ' (Filename, UpdateLinks, ReadOnly)
    For i = LBound(srcNames) To UBound(srcNames)
        CopyByHeader FindSheet(wb, CStr(srcNames(i))), ThisWorkbook.Worksheets(CStr(dstNames(i)))
        n = n + 1
    Next i
    wb.Close False
    ImportWorkbook = n
    Exit Function

EH:
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    On Error GoTo 0
    Err.Raise errNum, "ImportWorkbook", errDesc
End Function

'------------------------------------------------------------------------------
' ブック内から名前一致のワークシートを返す（なければエラー）
'------------------------------------------------------------------------------
Private Function FindSheet(ByVal wb As Workbook, ByVal nm As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If ws.Name = nm Then
            Set FindSheet = ws
            Exit Function
        End If
    Next ws
    Err.Raise ERR_BASE + 5, , "インプットExcelにシート「" & nm & "」がありません。"
End Function

'------------------------------------------------------------------------------
' 転記元（1行目見出し）→ 転記先（HEADER_ROW 見出し）へ見出し名で対応付けて転記
'------------------------------------------------------------------------------
Private Sub CopyByHeader(ByVal src As Worksheet, ByVal dst As Worksheet)
    Dim nDst As Long, nSrc As Long, srcLast As Long, nRows As Long
    Dim c As Long, j As Long, r As Long
    Dim colMap() As Long
    Dim missing As String, h As String
    Dim srcVals As Variant, tmp As Variant
    Dim outVals() As Variant

    ' 転記先の必要列（HEADER_ROW を左から空セルまで）
    Do While Len(Trim$(CStr(dst.Cells(HEADER_ROW, nDst + 1).Value))) > 0
        nDst = nDst + 1
    Loop
    ' 転記元の見出し列数（1行目を左から空セルまで）
    Do While Len(Trim$(CStr(src.Cells(1, nSrc + 1).Value))) > 0
        nSrc = nSrc + 1
    Loop
    If nSrc = 0 Then
        Err.Raise ERR_BASE + 3, , "インプット「" & src.Name & "」の1行目に見出しがありません。"
    End If
    ' 転記元の最終行（1列目が連続している範囲）
    srcLast = 1
    Do While Len(CStr(src.Cells(srcLast + 1, 1).Value)) > 0
        srcLast = srcLast + 1
    Loop

    ' 見出しの対応付け
    ReDim colMap(1 To nDst)
    For c = 1 To nDst
        h = Trim$(CStr(dst.Cells(HEADER_ROW, c).Value))
        For j = 1 To nSrc
            If Trim$(CStr(src.Cells(1, j).Value)) = h Then
                colMap(c) = j
                Exit For
            End If
        Next j
        If colMap(c) = 0 Then missing = missing & IIf(Len(missing) > 0, "、", "") & h
    Next c
    If Len(missing) > 0 Then
        Err.Raise ERR_BASE + 4, , "インプット「" & src.Name & "」に必要な見出しがありません：" & missing
    End If

    ClearBody dst, nDst
    nRows = srcLast - 1
    If nRows = 0 Then Exit Sub

    ' 表示形式を先に引き継ぐ（文字列の社員番号等が数値化されないように）
    On Error Resume Next
    For c = 1 To nDst
        dst.Cells(FIRST_ROW, c).Resize(nRows, 1).NumberFormat = src.Cells(2, colMap(c)).NumberFormat
    Next c
    On Error GoTo 0

    srcVals = src.Range(src.Cells(2, 1), src.Cells(srcLast, nSrc)).Value
    If Not IsArray(srcVals) Then          ' 1セルのみの場合
        tmp = srcVals
        ReDim srcVals(1 To 1, 1 To 1)
        srcVals(1, 1) = tmp
    End If

    ReDim outVals(1 To nRows, 1 To nDst)
    For r = 1 To nRows
        For c = 1 To nDst
            outVals(r, c) = srcVals(r, colMap(c))
        Next c
    Next r
    dst.Cells(FIRST_ROW, 1).Resize(nRows, nDst).Value = outVals

    FormatBody dst.Cells(FIRST_ROW, 1).Resize(nRows, nDst)
End Sub

'------------------------------------------------------------------------------
' 識別子列の表記統一（前後空白除去・半角化・大文字化）
'------------------------------------------------------------------------------
Private Sub NormalizeIds()
    CleanColumn SH_HR, 1       ' 社員番号
    CleanColumn SH_ASSET, 1    ' 資産番号
    CleanColumn SH_ASSET, 5    ' シリアル
    CleanColumn SH_ASSET, 6    ' 使用者社員番号
    CleanColumn SH_INV, 2      ' シリアル
    CleanColumn SH_INV, 3      ' ログオンユーザー（社員番号）
    CleanColumn SH_USE, 1      ' 社員番号
End Sub

'------------------------------------------------------------------------------
' 指定列の文字列セルを Trim → 半角 → 大文字 に整形（変化した場合のみ書き戻し）
'------------------------------------------------------------------------------
Private Sub CleanColumn(ByVal sheetName As String, ByVal col As Long)
    Dim ws As Worksheet
    Dim r As Long, lr As Long
    Dim v As Variant
    Dim s As String

    Set ws = ThisWorkbook.Worksheets(sheetName)
    lr = LastRow(ws)
    For r = FIRST_ROW To lr
        v = ws.Cells(r, col).Value
        If VarType(v) = vbString Then
            s = UCase$(Trim$(StrConv(Trim$(v), vbNarrow)))
            If s <> v Then ws.Cells(r, col).Value = s
        End If
    Next r
End Sub

'------------------------------------------------------------------------------
' パスからファイル名部分を取り出す
'------------------------------------------------------------------------------
Private Function FileNameOf(ByVal path As String) As String
    Dim p As Long
    p = InStrRev(path, Application.PathSeparator)
    If p = 0 Then p = InStrRev(path, "/")
    FileNameOf = Mid$(path, p + 1)
End Function
