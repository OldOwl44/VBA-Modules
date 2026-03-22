Attribute VB_Name = "PathUtils"
Option Explicit

' ===========================================
' Module Overview: パス関係の処理を扱うモジュール
' Contents:
'   - combinePath: 区切り文字を補完しつつ、与えられたパス文字列を結合する
' ===========================================

Public Function combinePath(ByVal base As String, ByVal file As String) As String
    ' [Description] : バックスラッシュを補完しつつベースパスとファイル名を結合して返す
    If Right(base, 1) <> "\" Then
        base = base & "\"
    End If
    combinePath = base & file
End Function
