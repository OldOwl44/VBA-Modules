Attribute VB_Name = "DataUtils"
Option Explicit

' ===========================================
' Module: ワークシート操作に依存しない、純粋なデータ処理を行うモジュール
' Contents:
'   - concatArrays: 2つの2次元配列を縦方向に結合する
'   - safeConcatArray: 渡された配列が空でも正常に処理を進める為の concatArrays のラッパー
'   - aryCount: 1次元配列の要素数を返す
' ===========================================

Private Function concatArrays(ByRef ary1 As Variant, ByRef ary2 As Variant) As Variant
    ' ===========================================
    ' Name        : concatArrays
    ' Description : 2次元配列を縦(行)方向に結合する
    '
    ' Parameters  :
    '     ary1 [Variant] - 先頭に来る側の2次元配列
    '     ary2 [Variant] - 後ろに結合される側の2次元配列
    '
    ' Returns     : 結合された配列
    ' Dependencies: -
    ' Example     :
    '     newAry = concatArrays(ary1, ary2)
    ' Remarks     : 結合する2つの2次元配列の列数(1次元目の要素数)は揃えておくこと
    ' ===========================================
    Dim row1 As Long, row2 As Long, col As Long
    Dim newAry() As Variant
    Dim i As Long, j As Long

    row1 = UBound(ary1, 1) - LBound(ary1, 1) + 1
    row2 = UBound(ary2, 1) - LBound(ary2, 1) + 1
    col = UBound(ary1, 2) - LBound(ary1, 2) + 1

    If col <> (UBound(ary2, 2) - LBound(ary2, 2) + 1) Then
        Err.Raise vbObjectError, "DataUtils.concatArrays", "列数が一致していません"
    End If

    ReDim newAry(1 To row1 + row2, 1 To col)

    For i = 1 To row1
        For j = 1 To col
            newAry(i, j) = ary1(i, j)
        Next j
    Next i

    For i = 1 To row2
        For j = 1 To col
            newAry(row1 + i, j) = ary2(i, j)
        Next j
    Next i

    concatArrays = newAry
End Function

Public Function safeConcatArray(ByRef ary1 As Variant, ByRef ary2 As Variant) As Variant
    ' [Description] : 引数の配列が空でも安全に結合する為のconcatArraysのラッパー
    If IsEmpty(ary1) And IsEmpty(ary2) Then
        safeConcatArray = Empty
    ElseIf IsEmpty(ary1) Then
        safeConcatArray = ary2
    ElseIf IsEmpty(ary2) Then
        safeConcatArray = ary1
    Else
        safeConcatArray = concatArrays(ary1, ary2)
    End If
End Function

Public Function aryCount(ByRef ary() As Variant) As Long
    ' [Description] : 配列の要素数を返す
    aryCount = UBound(ary) - LBound(ary) + 1
End Function
