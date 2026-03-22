Attribute VB_Name = "WorkbookUtils"
Option Explicit

' ===========================================
' Module Overview: ブックに対する操作を行うモジュール
' Contents:
'   - openCheck : 指定された名前のファイルが既に開かれているか確認する
'   - openBook : 指定されたファイルの存在確認を行いオープンする
' ===========================================


Public Function openCheck(ByVal bookName As String) As Boolean
    ' [Description] : 指定された名前のファイルが既に開かれているか確認する
    openCheck = False

    Dim wb As Workbook
    For Each wb In Workbooks
        If wb.name = bookName Then
            openCheck = True
            Exit For
        End If
    Next wb
End Function


Public Function openBook(ByVal fullPath As String) As Workbook
    ' [Description] : 指定されたファイルの存在確認をし、ファイルを開いてブックオブジェクトを返す
    Set openBook = Nothing
    If Dir(fullPath) <> "" Then
        Set openBook = Workbooks.Open(fullPath)
    End If
End Function
