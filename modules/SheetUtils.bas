Attribute VB_Name = "SheetUtils"
Option Explicit

' ===========================================
' Module Overview : ワークシート操作を行うモジュール
' Contents:
'   - activedCheckForSheet : 指定のシートをアクティブにする
'   - sortByNum : 指定のキー(数値とする)列を使って指定範囲の昇順ソートを行う
'   - convertStrNum : 指定列の値を文字列の列と数値の列の2つの列に整える
'   - composite : currentValue範囲の値をベースにchangeValue範囲に値があるセルだけを更新したデータをcomp範囲に出力する
'   - joinNotes : addColとorigColの内容を結合してjoin列に出力する
' Dependencies: RangeUtils
' ===========================================


Public Sub activedCheckForSheet(ByVal sheetName As String)
    ' [Description] : 指定のシートがアクティブかどうかを確認し、非アクティブの場合はアクティブにする
    If ActiveSheet.name <> sheetName Then
        ThisWorkbook.Worksheets(sheetName).Activate
    End If
End Sub


Public Sub sortByNum(ByRef targetRange As Range, ByVal keyCol As Long)
    ' [Description] : 指定のキー(数値とする)列を使って指定範囲の昇順ソートを行う
    Dim ws As Worksheet
    Set ws = targetRange.Parent

    With ws.sort
        .SortFields.Clear
        .SortFields.Add key:=targetRange.Columns(keyCol), _
            SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
        .SetRange targetRange
        .Header = xlYes
        .MatchCase = True
        .Orientation = xlTopToBottom
        .Apply
    End With
End Sub


Public Sub convertStrNum(ByRef origin As Range, ByVal outType As String, ByRef casted As Range)
    ' ===========================================
    ' Name        : convertStrNum
    ' Description : 指定列の値を指定した型 (文字列 or 数値) へ変換する
    '
    ' Parameters  :
    '     origin [Range] - 元にする値の範囲
    '     outType [String] - "num"か"str"で変換する型を指定する
    '     casted [Range] - 型変換された値が出力される列
    '
    ' Example     :
    '     convertStrNum origin, "str", casted
    ' ===========================================
    Dim valArr As Variant

    If origin.Rows.Count = 1 Then
        Dim temp(1 To 1, 1 To 1) As Variant
        temp(1, 1) = origin.Value
        valArr = temp
    Else
        valArr = origin.Value
    End If

    Dim i As Long
    For i = 1 To UBound(valArr)
        If outType = "num" Then
            valArr(i, 1) = CDec(valArr(i, 1))
        ElseIf outType = "str" Then
            valArr(i, 1) = CStr(valArr(i, 1))
        Else
            Debug.Print ("Sub convertStrNum : 型変換エラー")
        End If
    Next i
    casted.Value = valArr
End Sub


Public Sub composite(ByRef currentValue As Range, ByRef changeValue As Range, ByRef comp As Range)
    ' [Description] : currentValue範囲の値をベースにchangeValue範囲に値があるセルだけを更新したデータをcomp範囲に出力する
    currentValue.Copy
    comp.PasteSpecial xlPasteValues
    changeValue.Copy
    comp.PasteSpecial Paste:=xlPasteValues, SkipBlanks:=True
End Sub


Public Sub joinNotes(ByRef addCol As Range, ByRef origCol As Range, ByRef join As Range)
    ' ===========================================
    ' Name        : joinNotes
    ' Description : addColとorigColの内容を結合してjoin列に出力する
    ' 
    ' Parameters  :
    '     addCol [Range] - 追加する値を持つ範囲
    '     origCol [Range] - 追加される値を持つ範囲
    '     join [Range] - 元の値と追加の値を結合した値を出力する範囲
    '
    ' Dependencies: RangeUtils
    ' Example     :
    '     joinNotes addCol, origCol, join
    ' ===========================================
    Dim addVals As Variant, origVals As Variant, joinVals() As Variant
    Dim i As Long, rowCount As Long

    rowCount = addCol.Rows.Count
    addVals = RangeUtils.toArray(addCol)
    origVals = RangeUtils.toArray(origCol)
    ReDim joinVals(1 To rowCount, 1 To 1)

    For i = 1 To rowCount
        If Not RangeUtils.blankCheck(addVals(i, 1)) Then
            If Not RangeUtils.blankCheck(origVals(i, 1)) Then
                joinVals(i, 1) = addVals(i, 1) & vbLf & origVals(i, 1)
            Else
                joinVals(i, 1) = addVals(i, 1)
            End If
        Else
            If Not RangeUtils.blankCheck(origVals(i, 1)) Then
                joinVals(i, 1) = origVals(i, 1)
            End If
        End If
    Next i

    join.Value = joinVals
End Sub
