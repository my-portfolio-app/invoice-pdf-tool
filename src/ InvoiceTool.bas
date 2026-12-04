Attribute VB_Name = "Module1"
Option Explicit

Private Const 明細開始行 As Long = 11
Private Const 明細終了行 As Long = 25

' 入力内容を確認し、問題があればメッセージを返す(問題がなければ空文字を返す)
Public Function 入力エラー確認() As String
    Dim ws As Worksheet
    Dim i As Long
    Dim 品目 As String
    Dim 数量 As Variant
    Dim 明細件数 As Long
    Dim msg As String

    Set ws = ThisWorkbook.Worksheets("入力")

    If Trim(CStr(ws.Range("C4").Value)) = "" Then
        msg = "取引先を選んでください。(入力シートのC4)"
    ElseIf Application.WorksheetFunction.CountIf(ThisWorkbook.Worksheets("取引先").Range("A2:A30"), ws.Range("C4").Value) = 0 Then
        msg = "選ばれた取引先が、取引先マスタにありません。リストから選び直してください。"
    ElseIf Not IsDate(ws.Range("C5").Value) Then
        msg = "請求日に、日付を入力してください。(C5)"
    End If

    If msg = "" Then
        For i = 明細開始行 To 明細終了行
            品目 = Trim(CStr(ws.Cells(i, 2).Value))
            数量 = ws.Cells(i, 3).Value

            If 品目 = "" And CStr(数量) = "" Then
                ' 空の行は無視する
            ElseIf 品目 = "" Then
                msg = (i - 明細開始行 + 1) & "行目: 品目を選んでください。"
            ElseIf Not IsNumeric(数量) Then
                msg = (i - 明細開始行 + 1) & "行目: 数量を数字で入力してください。"
            ElseIf CDbl(数量) <= 0 Then
                msg = (i - 明細開始行 + 1) & "行目: 数量は1以上で入力してください。"
            ElseIf CStr(ws.Cells(i, 4).Value) = "" Then
                msg = (i - 明細開始行 + 1) & "行目: 「" & 品目 & "」が商品マスタにありません。"
            Else
                明細件数 = 明細件数 + 1
            End If

            If msg <> "" Then Exit For
        Next i
    End If

    If msg = "" And 明細件数 = 0 Then
        msg = "明細が1行もありません。品目と数量を入力してください。"
    End If

    入力エラー確認 = msg
End Function

' 履歴シートを見て、指定した年の次の請求書番号(例: INV-2026-0004)を返す
Public Function 次の請求書番号(年 As Long) As String
    Dim ws As Worksheet
    Dim 最終行 As Long
    Dim i As Long
    Dim s As String
    Dim 接頭辞 As String
    Dim n As Long
    Dim 最大 As Long

    Set ws = ThisWorkbook.Worksheets("履歴")
    接頭辞 = "INV-" & 年 & "-"
    最終行 = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row

    For i = 2 To 最終行
        s = CStr(ws.Cells(i, 2).Value)
        If Left(s, Len(接頭辞)) = 接頭辞 Then
            n = Val(Mid(s, Len(接頭辞) + 1))
            If n > 最大 Then 最大 = n
        End If
    Next i

    次の請求書番号 = 接頭辞 & Format(最大 + 1, "0000")
End Function

' 動作確認用: 入力を確認して、請求書番号を入力シートのC7に入れる
Sub テスト_番号付与()
    Dim msg As String
    Dim ws As Worksheet

    msg = 入力エラー確認()
    If msg <> "" Then
        MsgBox msg, vbExclamation
        Exit Sub
    End If

    Set ws = ThisWorkbook.Worksheets("入力")
    ws.Range("C7").Value = 次の請求書番号(Year(ws.Range("C5").Value))
    MsgBox "請求書番号: " & ws.Range("C7").Value, vbInformation
End Sub

' 「請求書」シートをPDFで保存し、履歴に記録する(ボタンに割り当てる本体)
Sub 請求書をPDF出力()
    Dim msg As String
    Dim wsIn As Worksheet
    Dim wsHi As Worksheet
    Dim フォルダ As String
    Dim 番号 As String
    Dim ファイル名 As String
    Dim フルパス As String
    Dim 次の行 As Long
    Dim 記録済み As Boolean

    On Error GoTo エラー処理

    Set wsIn = ThisWorkbook.Worksheets("入力")
    Set wsHi = ThisWorkbook.Worksheets("履歴")

    ' 1. 入力の確認
    msg = 入力エラー確認()
    If msg <> "" Then
        MsgBox msg, vbExclamation
        Exit Sub
    End If

    ' 2. 保存先フォルダの確認
    フォルダ = Trim(CStr(wsIn.Range("C8").Value))
    If フォルダ = "" Then
        MsgBox "PDFの保存先フォルダを、入力シートのC8に入力してください。", vbExclamation
        Exit Sub
    End If
    If Right(フォルダ, 1) <> Application.PathSeparator Then フォルダ = フォルダ & Application.PathSeparator
    If Not フォルダ存在(フォルダ) Then
        MsgBox "保存先のフォルダが見つかりません。C8のパスを確認してください。" & vbCrLf & フォルダ, vbExclamation
        Exit Sub
    End If

    ' 3. 請求書番号を決めて、発行してよいか確認
    番号 = 次の請求書番号(Year(wsIn.Range("C5").Value))
    ファイル名 = 番号 & ".pdf"
    フルパス = フォルダ & ファイル名

    If MsgBox("請求書を発行します。" & vbCrLf & _
              "請求書番号: " & 番号 & vbCrLf & _
              "取引先: " & wsIn.Range("C4").Value & vbCrLf & _
              "よろしいですか?", vbYesNo + vbQuestion) = vbNo Then
        Exit Sub
    End If

    ' 4. 同じ名前のファイルがあれば、上書きしてよいか確認
    If Dir(フルパス) <> "" Then
        If MsgBox(ファイル名 & " は、すでにあります。上書きしますか?", vbYesNo + vbExclamation) = vbNo Then
            Exit Sub
        End If
    End If

    ' 5. 番号を入力シートに入れて、請求書シートに反映してからPDF出力
    wsIn.Range("C7").Value = 番号
    Application.Calculate
    ThisWorkbook.Worksheets("請求書").ExportAsFixedFormat _
        Type:=xlTypePDF, _
        FileName:=フルパス, _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=False, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=False

    ' 6. 履歴に記録
    次の行 = wsHi.Cells(wsHi.Rows.Count, 2).End(xlUp).Row + 1
    wsHi.Cells(次の行, 1).Value = Format(Now, "yyyy/mm/dd hh:nn")
    wsHi.Cells(次の行, 2).Value = 番号
    wsHi.Cells(次の行, 3).Value = wsIn.Range("C4").Value
    wsHi.Cells(次の行, 4).Value = wsIn.Range("C5").Value
    wsHi.Cells(次の行, 4).NumberFormat = "yyyy/mm/dd"
    wsHi.Cells(次の行, 5).Value = ThisWorkbook.Worksheets("請求書").Range("F34").Value
    wsHi.Cells(次の行, 5).NumberFormat = "#,##0"
    wsHi.Cells(次の行, 6).Value = ファイル名
    記録済み = True

    MsgBox "請求書を発行しました。" & vbCrLf & フルパス, vbInformation
    Exit Sub

エラー処理:
    ' 履歴に記録する前に失敗したときは、番号を元に戻す(次回、同じ番号を使えるように)
    If Not 記録済み Then wsIn.Range("C7").ClearContents
    MsgBox "PDFの出力中にエラーが発生しました。" & vbCrLf & _
           "保存先のフォルダへのアクセス許可を確認してください。" & vbCrLf & _
           Err.Number & ": " & Err.Description, vbCritical
End Sub

' フォルダがあるか調べる(存在しないフォルダでDirがエラーになる性質を使う)
Private Function フォルダ存在(パス As String) As Boolean
    Dim r As String
    Dim 結果 As Boolean

    On Error Resume Next
    r = Dir(パス & "*")
    結果 = (Err.Number = 0)
    On Error GoTo 0

    フォルダ存在 = 結果
End Function

' 次の請求書を作る前に、明細と請求書番号を消す
Sub 明細をクリア()
    If MsgBox("明細と請求書番号を消します。よろしいですか?", vbYesNo + vbQuestion) = vbNo Then Exit Sub

    With ThisWorkbook.Worksheets("入力")
        .Range("B11:C25").ClearContents
        .Range("C7").ClearContents
    End With
End Sub
