Attribute VB_Name = "M06_Log"
Option Explicit
'==============================================================================
' 実行ログと保管
'==============================================================================

'------------------------------------------------------------------------------
' LOG_実行ログ の次の行に 日時・実行者・処理・結果・メッセージ を追記
'   ※ ログ記録の失敗は呼び出し元へ伝えない（業務処理を優先）
'------------------------------------------------------------------------------
Public Sub WriteLog(ByVal procName As String, ByVal result As String, Optional ByVal msg As String = "")
    Dim ws As Worksheet
    Dim r As Long

    On Error Resume Next
    Set ws = LogSheet()
    If ws Is Nothing Then Exit Sub

    r = LastRow(ws) + 1
    ws.Cells(r, 1).Value = Now
    ws.Cells(r, 1).NumberFormat = "yyyy/mm/dd hh:mm:ss"
    ws.Cells(r, 2).Value = Application.UserName
    ws.Cells(r, 3).Value = procName
    ws.Cells(r, 4).Value = result
    ws.Cells(r, 5).Value = msg
    FormatBody ws.Cells(r, 1).Resize(1, 5)
End Sub

'------------------------------------------------------------------------------
' ブックと同じ場所の「棚卸保管」フォルダーへ日時付きの保管コピーを作成
'   ※ silent は互換のため受け取るのみ
'------------------------------------------------------------------------------
Public Sub WriteLogAndArchive(Optional ByVal silent As Boolean = False)
    Dim sep As String, folder As String, baseName As String, fn As String
    Dim p As Long
    Dim t As Date

    If Len(ThisWorkbook.Path) = 0 Then
        WriteLog "WriteLogAndArchive", "スキップ", "ブックが未保存のため保管コピーを作成しませんでした"
        Exit Sub
    End If

    sep = Application.PathSeparator
    folder = ThisWorkbook.Path & sep & "棚卸保管"
    If Len(Dir(folder, vbDirectory)) = 0 Then MkDir folder

    baseName = ThisWorkbook.Name
    p = InStrRev(baseName, ".")
    If p > 0 Then baseName = Left$(baseName, p - 1)
    t = Now
    fn = folder & sep & baseName & "_" & Format$(t, "yyyymmdd") & "_" & _
         Right$("0" & Hour(t), 2) & Right$("0" & Minute(t), 2) & Right$("0" & Second(t), 2) & ".xlsm"

    WriteLog "WriteLogAndArchive", "完了", "保管先=" & fn
    ThisWorkbook.SaveCopyAs fn
End Sub
