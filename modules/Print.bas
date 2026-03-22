Attribute VB_Name = "Print"
Option Explicit

' ===========================================
' Module Overview: 画面やウィンドウにメッセージを表示する為のモジュール
' Contents:
'   - showError: 現在のエラーオブジェクトの情報を表示する
' ===========================================

Public Sub showError()
    MsgBox "Error in   : " & Err.Source & vbCrLf & _
        "Number     : " & Err.Number & vbCrLf & _
        "Description: " & Err.Description, _
        vbCritical, "エラーが発生しました。"
End Sub
