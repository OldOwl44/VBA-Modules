Attribute VB_Name = "RangeUtils"
Option Explicit

' ===========================================
' Module Overview: シートの書き換えを伴わない、任意の範囲に対する処理を行うモジュール
' Contents:
'   - findTargetColumnNum: 指定のシートから指定のヘッダーが何列目に存在するかを探索して返す
'   - lastDetection: 指定のシートの最終行と最終列を取得する
'   - blankCheck: 指定の値が空かどうかを調べる
'   - getRange: 指定のシートから任意の範囲を取得する
'   - toArray: 指定の範囲を配列に変換する
'   - getDataRange: シートのデータが入力されている範囲全体を取得する
' ===========================================


Public Function findTargetColumnNum(ByRef ws As Worksheet, ByVal target As String) As Long
    ' ===========================================
    ' Name        : findTargetColumnNum
    ' Description : 指定のシートから指定のヘッダーの列数を探索して返す
    '
    ' Parameters  :
    '     ws [Worksheet] - 列数を探索するシート
    '     target [String] - 列数を知りたいヘッダータイトル
    '
    ' Returns     : 探知した列数
    ' Dependencies: -
    ' Example     :
    '     tarCol = findTargetColumnNum(ws, "JAN")
    ' Remarks     : -
    ' ===========================================
    Dim lastCol As Long
    Dim result As Range

    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    Set result = ws.Range(ws.Cells(1, 1), ws.Cells(1, lastCol)).Find(target, LookAt:=xlWhole, MatchCase:=True)
    If result Is Nothing Then
        findTargetColumnNum = 0
    Else
        findTargetColumnNum = result.Column
    End If
End Function


Public Sub lastDetection(ByRef ws As Worksheet, ByRef row As Long, ByRef col As Long, Optional ByVal head As Long = 1)
    ' ===========================================
    ' Name        : lastDetection
    ' Description : 指定のシートの最終行と最終列を取得する
    '
    ' Parameters  :
    '     ws [Worksheet] - 対象のシートオブジェクト
    '     row [Long] - 最終行数を格納する為の変数参照
    '     col [Long] - 最終列数を格納する為の変数参照
    '     head [Long] - 最終行取得の目安にする列の番号
    '
    ' Returns     : - 最終行番号と最終列番号 (引数の変数の値を書き換える)
    ' Example     :
    '     lastDetection ws, lastRow, lastCol, 3
    ' ===========================================
    With ws
        row = .Cells(.Rows.Count, head).End(xlUp).row
        col = .Cells(1, .Columns.Count).End(xlToLeft).Column
    End With
End Sub


Public Function blankCheck(ByVal val As Variant) As Boolean
    ' [Description] : 指定の値が空かどうかを調べる
    If IsEmpty(val) Then
        blankCheck = True
    ElseIf VarType(val) = vbString Then
        blankCheck = (Trim(val) = "")
    Else
        blankCheck = False
    End If
End Function


Public Function getRange(ByRef ws As Worksheet, ByVal startCol As Long, ByVal lastCol As Long, ByVal startRow As Long, ByVal lastRow As Long) As Range
    ' [Description] : 指定のシートから任意の範囲を取得する
    With ws
        Set getRange = .Range(.Cells(startRow, startCol), .Cells(lastRow, lastCol))
    End With
End Function


Public Function toArray(ByRef rng As Range) As Variant
    ' [Description] : 指定の範囲を配列に変換する
    If rng.Cells.Count = 1 Then
        Dim arr(1 To 1, 1 To 1) As Variant
        arr(1, 1) = rng.Value
        toArray = arr
    Else
        toArray = rng.Value
    End If
End Function


Public Function getDataRange(ByRef ws As Worksheet, Optional ByVal keyCol As Long = 1) As Range
    ' [Description]: シートのデータが入力されている範囲全体を取得する
    Dim lastRow As Long, lastCol As Long
    Dim result As Range

    lastDetection ws, lastRow, lastCol, keyCol
    With ws
        Set result = .Range(.Cells(1, 1), .Cells(lastRow, lastCol))
    End With

    Set getDataRange = result
End Function
