Attribute VB_Name = "M99_Export"
Option Explicit
'==============================================================================
' VBAモジュールを src\vba へ一括エクスポート（Git 管理用）
'   ・ブックはリポジトリ直下の tool フォルダーに置き、出力先は ..\src\vba を想定
'   ・事前に Excel のトラストセンターで
'     「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」を有効にすること
'==============================================================================

Public Sub ExportModules()
    Dim comp As Object
    Dim sep As String, root As String, outDir As String, ext As String
    Dim n As Long

    sep = Application.PathSeparator
    root = ThisWorkbook.Path & sep & ".."
    If Len(Dir(root & sep & "src", vbDirectory)) = 0 Then root = ThisWorkbook.Path
    If Len(Dir(root & sep & "src", vbDirectory)) = 0 Then MkDir root & sep & "src"
    outDir = root & sep & "src" & sep & "vba"
    If Len(Dir(outDir, vbDirectory)) = 0 Then MkDir outDir

    For Each comp In ThisWorkbook.VBProject.VBComponents
        ext = ""
        Select Case comp.Type
            Case 1: ext = ".bas"                                     ' 標準モジュール
            Case 2: ext = ".cls"                                     ' クラスモジュール
            Case 3: ext = ".frm"                                     ' ユーザーフォーム
            Case 100: If comp.CodeModule.CountOfLines > 1 Then ext = ".cls"   ' ThisWorkbook / シート
        End Select
        If Len(ext) > 0 And comp.Name <> "M99_Export" Then
            comp.Export outDir & sep & comp.Name & ext
            n = n + 1
        End If
    Next comp

    MsgBox n & " 件のモジュールをエクスポートしました。" & vbLf & outDir, vbInformation, "ExportModules"
End Sub
