Attribute VB_Name = "M00_Main"
Option Explicit
'==============================================================================
' IT資産・ライセンス 定期棚卸 照合ツール － メイン
'
'  手順1 : Main_RunInventory
'          インプットExcel取込 → ID正規化 → 照合・差異判定 → ライセンス集計 → サマリ作成
'  （担当者レビュー：OUT_照合結果 の「要」行を確認し、対象外は担当者コメントに「除外」と記入）
'  手順2 : Step2_ExportRequests
'          部門別確認依頼の作成 → 実行ログ記録 → ブックの保管コピー作成
'
'  ※ OUT_ / LOG_ で始まるシートは、存在しない場合に自動生成します。
'==============================================================================

'--- シート名 -----------------------------------------------------------------
Public Const SH_COVER As String = "00_表紙"
Public Const SH_HR As String = "IN_人事マスタ"
Public Const SH_ASSET As String = "IN_資産台帳"
Public Const SH_INV As String = "IN_インベントリ"
Public Const SH_LIC As String = "IN_ライセンス契約"
Public Const SH_USE As String = "IN_ソフト利用実績"
Public Const SH_RESULT As String = "OUT_照合結果"
Public Const SH_LICOUT As String = "OUT_ライセンス過不足"
Public Const SH_REQ As String = "OUT_部門別確認依頼"
Public Const SH_SUMMARY As String = "OUT_サマリ"
Public Const SH_LOG As String = "LOG_実行ログ"

'--- 表の基準位置 -------------------------------------------------------------
Public Const HEADER_ROW As Long = 4          ' 見出し行
Public Const FIRST_ROW As Long = 5           ' データ開始行
Public Const BASE_DATE_CELL As String = "B7" ' 表紙の棚卸基準日セル

'--- 独自エラー番号の基点（vbObjectError と同じ値） ------------------------
Public Const ERR_BASE As Long = &H80040000

'--- 図形用の定数（Office ライブラリ参照に依存しないよう値で定義） -----------
Private Const SHAPE_ROUNDED_RECT As Long = 5   ' msoShapeRoundedRectangle
Private Const MSO_FALSE As Long = 0            ' msoFalse

'------------------------------------------------------------------------------
' 手順1：照合を実行（表紙ボタン①）
'------------------------------------------------------------------------------
Public Sub Main_RunInventory()
    RunStep1 False, ""
End Sub

'------------------------------------------------------------------------------
' 手順2：確認依頼を作成（表紙ボタン②）
'------------------------------------------------------------------------------
Public Sub Step2_ExportRequests()
    RunStep2 False
End Sub

'------------------------------------------------------------------------------
' 手順1 本体
'   silent    : True の場合、このメソッドからのメッセージを表示しない
'   inputPath : 取り込むインプットExcelのパス（空の場合は ImportAndNormalize の動作に従う）
'------------------------------------------------------------------------------
Public Sub RunStep1(Optional ByVal silent As Boolean = False, Optional ByVal inputPath As String = "")
    Dim baseDate As Date
    Dim errMsg As String

    On Error GoTo EH
    baseDate = GetBaseDate()
    Application.ScreenUpdating = False
    WriteLog "Main_RunInventory", "開始", "基準日=" & Format$(baseDate, "yyyy/mm/dd")

    If Not ImportAndNormalize(silent, inputPath) Then
        Application.ScreenUpdating = True
        Exit Sub
    End If

    MatchAndJudge baseDate
    AggregateLicenses baseDate
    BuildSummary baseDate

    Application.ScreenUpdating = True
    On Error Resume Next
    ThisWorkbook.Worksheets(SH_RESULT).Activate
    On Error GoTo 0

    If Not silent Then
        MsgBox "照合が完了しました。" & vbLf & vbLf & _
               "「" & SH_RESULT & "」で対応要否が「要」の行を確認してください。" & vbLf & _
               "確認依頼の対象外とする行は、担当者コメント（黄色の列）に「除外」と記入します。" & vbLf & vbLf & _
               "確認が済んだら、表紙の「② 確認依頼を作成」を実行してください。", _
               vbInformation, "① 照合を実行"
    End If
    Exit Sub

EH:
    errMsg = Err.Description
    Application.ScreenUpdating = True
    WriteLog "Main_RunInventory", "エラー", errMsg
    If Not silent Then
        MsgBox "処理を中断しました。" & vbLf & vbLf & errMsg, vbExclamation, "① 照合を実行"
    End If
End Sub

'------------------------------------------------------------------------------
' 手順2 本体
'   silent : True の場合、完了・エラーのメッセージを表示しない
'------------------------------------------------------------------------------
Public Sub RunStep2(Optional ByVal silent As Boolean = False)
    Dim baseDate As Date
    Dim n As Long
    Dim errMsg As String

    On Error GoTo EH
    If Not SheetExists(SH_RESULT) Then
        Err.Raise ERR_BASE + 10, , "「" & SH_RESULT & "」がありません。先に「① 照合を実行」を実行してください。"
    End If

    Application.ScreenUpdating = False
    baseDate = GetBaseDate()
    n = ExportDeptRequests(baseDate)
    WriteLogAndArchive silent
    Application.ScreenUpdating = True

    On Error Resume Next
    ThisWorkbook.Worksheets(SH_REQ).Activate
    On Error GoTo 0

    If Not silent Then
        MsgBox "部門別確認依頼を作成しました（" & n & " 件）。" & vbLf & vbLf & _
               "「" & SH_REQ & "」を所属長へ送付し、黄色の回答欄への記入を依頼してください。", _
               vbInformation, "② 確認依頼を作成"
    End If
    Exit Sub

EH:
    errMsg = Err.Description
    Application.ScreenUpdating = True
    WriteLog "Step2_ExportRequests", "エラー", errMsg
    If Not silent Then
        MsgBox "処理を中断しました。" & vbLf & vbLf & errMsg, vbExclamation, "② 確認依頼を作成"
    End If
End Sub

'------------------------------------------------------------------------------
' 表紙の棚卸基準日を取得（日付でなければエラー）
'------------------------------------------------------------------------------
Public Function GetBaseDate() As Date
    Dim v As Variant
    v = ThisWorkbook.Worksheets(SH_COVER).Range(BASE_DATE_CELL).Value
    If IsEmpty(v) Or Not IsDate(v) Then
        Err.Raise ERR_BASE + 1, , "「" & SH_COVER & "」の " & BASE_DATE_CELL & _
                  " に棚卸基準日を日付で入力してください。"
    End If
    GetBaseDate = CDate(v)
End Function

'------------------------------------------------------------------------------
' 1列目を HEADER_ROW の次行から下へ調べ、連続して値がある最終行を返す
'   （次行が空なら HEADER_ROW を返す）
'------------------------------------------------------------------------------
Public Function LastRow(ByVal ws As Worksheet) As Long
    Dim r As Long
    Dim v As Variant
    r = HEADER_ROW
    Do
        v = ws.Cells(r + 1, 1).Value
        If IsError(v) Then
            ' エラー値も「入力あり」として扱う
        ElseIf Len(CStr(v)) = 0 Then
            Exit Do
        End If
        r = r + 1
    Loop
    LastRow = r
End Function

'------------------------------------------------------------------------------
' 表紙に操作ボタンを用意（ブックを開いたときに実行）
'------------------------------------------------------------------------------
Public Sub EnsureButtons()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SH_COVER)
    If ws Is Nothing Then Exit Sub
    AddButton ws, "btnRunInventory", "① 照合を実行", "Main_RunInventory", ws.Range("E7")
    AddButton ws, "btnExportRequests", "② 確認依頼を作成", "Step2_ExportRequests", ws.Range("E9")
End Sub

'------------------------------------------------------------------------------
' 同名の図形がなければ、指定位置にマクロ実行ボタン（角丸四角形）を作成
'------------------------------------------------------------------------------
Private Sub AddButton(ByVal ws As Worksheet, ByVal nm As String, ByVal caption As String, _
                      ByVal macroName As String, ByVal pos As Range)
    Dim shp As Shape

    On Error Resume Next
    Set shp = ws.Shapes(nm)
    On Error GoTo 0
    If Not shp Is Nothing Then Exit Sub

    Set shp = ws.Shapes.AddShape(SHAPE_ROUNDED_RECT, pos.Left, pos.Top, 170, 30)
    shp.Name = nm
    shp.Fill.ForeColor.RGB = RGB(31, 78, 121)
    shp.Line.Visible = MSO_FALSE
    With shp.TextFrame
        .Characters.Text = caption
        .Characters.Font.Color = RGB(255, 255, 255)
        .Characters.Font.Bold = True
        .Characters.Font.Name = "Meiryo UI"
        .Characters.Font.Size = 11
        .HorizontalAlignment = xlHAlignCenter
        .VerticalAlignment = xlVAlignCenter
    End With
    shp.OnAction = macroName
End Sub
