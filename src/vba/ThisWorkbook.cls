VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit
'==============================================================================
' ブックを開いたときに、表紙へ操作ボタン（①照合を実行／②確認依頼を作成）を用意
'==============================================================================
Private Sub Workbook_Open()
    EnsureButtons
End Sub
