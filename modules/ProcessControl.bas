Attribute VB_Name = "ProcessControl"
Option Explicit

' ===========================================
' Module Overview: 処理の高速化や、各モジュールを組み合わせた上位の処理などを行うモジュール
' Contents:
'   - efficient: マクロ処理高速化の為の設定と解除を行う
' Dependencies: -
' ===========================================

Public Sub efficient(ByVal phase As String)
' ===========================================
' Name        : efficient
' Description : マクロ処理高速化の為の設定と解除を行う
'
' Parameters  :
'     phase [String] - "start" もしくは "end" の処理の段階に合わせた指定をする
'
' Returns     : -
' Dependencies: -
' Example     :
'     efficient "start"
' Remarks     : "start" もしくは "end" で処理の開始と終了時に使用する
' ===========================================
    If phase = "start" Then
        With Application
            .ScreenUpdating = False
            .Calculation = xlCalculationManual
            .ReferenceStyle = xlR1C1
        End With
        Exit Sub
    End If

    With Application
        .ReferenceStyle = xlA1
        .Calculation = xlCalculationAutomatic
        .ScreenUpdating = True
    End With

    If phase <> "end" Then
        Debug.Print "Sub efficient : 現在の処理フェーズを検出できませんでした"
        Debug.Print "設定をデフォルトに戻しました"
    End If
End Sub
