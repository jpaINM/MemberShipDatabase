Attribute VB_Name = "modShtValueChecker"
Option Explicit

Private Const HEADER_ROW As Long = 3
Private Const DATA_FIRST_ROW As Long = 4

Public Function CheckSheetValues() As Boolean

    Application.ScreenUpdating = False    ' 画面の描画を停止
    Application.Calculation = xlCalculationManual ' 自動計算を停止

    ' ヘッダー情報を取って、それごとに入力規則を確認する
    Dim wsTarget As Worksheet
    Dim lastCol As Long
    Dim lastRow As Long
    Dim col As Long
    Dim rowIdx As Long
    Dim header As String
    Dim value As Variant
    Dim errMsg As String
    Dim errorList As Collection
    Dim summary As String
    Dim i As Long

    Set wsTarget = ActiveSheet

    ' 3行目の最終列を取得
    lastCol = wsTarget.Cells(HEADER_ROW, wsTarget.Columns.Count).End(xlToLeft).Column
    If lastCol = 1 And IsEmpty(wsTarget.Cells(HEADER_ROW, 1).Value) Then
        MsgBox "3行目にヘッダーが見つかりません。", vbExclamation
        Exit function
    End If

    ' データ最終行を取得
    lastRow = GetLastDataRow(wsTarget, lastCol)

    Set errorList = New Collection

    wsTarget.Range(wsTarget.Cells(DATA_FIRST_ROW, 1), wsTarget.Cells(lastRow, lastCol)).Interior.ColorIndex = xlNone

    For col = 1 To lastCol
        If IsCheckboxColumn(wsTarget, col) Then GoTo NextCol   ' チェックボックス列は対象外

        header = NormalizeHeader(CStr(wsTarget.Cells(HEADER_ROW, col).Value2))
        For rowIdx = DATA_FIRST_ROW To lastRow
            value = wsTarget.Cells(rowIdx, col).Value
            If IsBlankValue(value) Then
                If header <> "備考" Then
                    errMsg = "未記入です。"
                    wsTarget.Cells(rowIdx, col).Interior.Color = RGB(255, 199, 206)
                End If
            Else
                errMsg = ValidateCell(header, value)
                If errMsg <> vbNullString Then
                    wsTarget.Cells(rowIdx, col).Interior.Color = RGB(255, 235, 156)
                End If
            End If
            If errMsg <> vbNullString Then
                errorList.Add wsTarget.Cells(rowIdx, col).Address(False, False) & " (" & header & "): " & errMsg
            End If
        Next rowIdx
NextCol:
    Next col

    ' 結果表示
    If errorList.Count = 0 Then
        MsgBox "入力規則のチェックを完了しました。問題はありません。", vbInformation
    Else
        summary = "以下の入力エラーが見つかりました（" & errorList.Count & "件）。" & vbCrLf
        For i = 1 To errorList.Count
            summary = summary & vbCrLf & errorList(i)
        Next i
        MsgBox summary, vbExclamation, "入力内容の確認"
    End If

    '画面表示を戻す。
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    
End function
' 指定列の最終入力行（最大）を返す
Private Function GetLastDataRow(ByVal ws As Worksheet, ByVal lastCol As Long) As Long
    Dim c As Long
    Dim r As Long
    Dim lastRow As Long

    lastRow = DATA_FIRST_ROW
    For c = 1 To lastCol
        If Not IsCheckboxColumn(ws, c) Then
            r = ws.Cells(ws.Rows.Count, c).End(xlUp).Row
            If r > lastRow Then lastRow = r
        End If
    Next c
    GetLastDataRow = lastRow
End Function

' チェックボックス列（特定技能外国人受入）かどうか
Private Function IsCheckboxColumn(ByVal ws As Worksheet, ByVal col As Long) As Boolean
    IsCheckboxColumn = (NormalizeHeader(CStr(ws.Cells(HEADER_ROW, col).Value2)) = "特定技能外国人受入")
End Function

' ヘッダー名から判定ルールを適用し、エラーがあればメッセージを返す
Private Function ValidateCell(ByVal header As String, ByVal value As Variant) As String
    Dim text As String
    Dim errMsg As String

    errMsg = vbNullString
    text = CStr(value)

    Select Case header
        Case "事業所名", "住所"
            If ContainsComma(text) Or ContainsLineBreak(text) Then
                errMsg = "カンマ・改行は入力できません。"
            End If
        Case "種類"
            If StrComp(text, "法人", vbBinaryCompare) <> 0 And _
               StrComp(text, "個人", vbBinaryCompare) <> 0 Then
                errMsg = "「法人」または「個人」を選択してください。"
            End If
        Case "郵便番号"
            If Len(text) <> 7 Or Not IsAsciiDigits(text) Then
                errMsg = "半角数字7桁で入力してください。"
            End If
        Case "事業所電話番号", "Fax番号", "代表者携帯電話番号"
            If Not IsAsciiDigits(text) Then
                errMsg = "半角数字のみで入力してください。"
            End If
        Case "メールアドレス"
            If InStr(1, text, "@", vbBinaryCompare) = 0 Or _
               ContainsSpaceOrLineBreak(text) Or _
               Application.WorksheetFunction.LenB(text) <> Application.WorksheetFunction.Len(text) Then
                errMsg = "メールアドレスを@付き、半角で入力してください。"
            End If
        Case "性", "名"
            If ContainsSpaceOrLineBreak(text) Or ContainsNameDigits(text) Then
                errMsg = "空白・改行・数字は入力できません。"
            End If
        Case "会員番号"
            If Not IsAsciiDigits(text) Then
                errMsg = "半角数字で入力してください。"
            End If
        Case "入会年月日", "退会年月日","日左連会員証発行日"
            If Not IsValidDate(value) Then
                errMsg = "1900/01/01のように、日付で入力してください。"
            End If
        Case "日左連会員番号"
            If Len(text) <> 9 Or Not IsAsciiDigits(text) Then
                errMsg = "半角数字9桁で入力してください。"
            End If
        Case "備考"
            If ContainsComma(text) Then
                errMsg = "カンマは入力できません。"
            End If
        ' Case Else: 未対応（検査しない）
    End Select

    ValidateCell = errMsg
End Function

Private Function NormalizeHeader(ByVal header As String) As String
    header = Replace(header, vbCrLf, "")
    header = Replace(header, vbLf, "")
    header = Replace(header, vbCr, "")
    NormalizeHeader = header
End Function

Private Function IsBlankValue(ByVal value As Variant) As Boolean
    If IsEmpty(value) Then
        IsBlankValue = True
    ElseIf VarType(value) = vbString Then
        IsBlankValue = (Len(value) = 0)
    End If
End Function

Private Function IsAsciiDigits(ByVal text As String) As Boolean
    Dim i As Long
    If Len(text) = 0 Then Exit Function
    For i = 1 To Len(text)
        If InStr(1, "0123456789", Mid$(text, i, 1), vbBinaryCompare) = 0 Then Exit Function
    Next i
    IsAsciiDigits = True
End Function

Private Function ContainsComma(ByVal text As String) As Boolean
    ContainsComma = (InStr(1, text, ",", vbBinaryCompare) > 0)
End Function

Private Function ContainsLineBreak(ByVal text As String) As Boolean
    ContainsLineBreak = (InStr(1, text, vbCr, vbBinaryCompare) > 0) Or _
                        (InStr(1, text, vbLf, vbBinaryCompare) > 0)
End Function

Private Function ContainsSpaceOrLineBreak(ByVal text As String) As Boolean
    ContainsSpaceOrLineBreak = (InStr(1, text, " ", vbBinaryCompare) > 0) Or _
                               (InStr(1, text, ChrW(&H3000), vbBinaryCompare) > 0) Or _
                               ContainsLineBreak(text)
End Function

Private Function ContainsNameDigits(ByVal text As String) As Boolean
    Dim i As Long
    Dim charCode As Long
    For i = 1 To Len(text)
        charCode = AscW(Mid$(text, i, 1))
        If charCode < 0 Then charCode = charCode + 65536
        If (charCode >= 48 And charCode <= 57) Or _
           (charCode >= &HFF10 And charCode <= &HFF19) Then
            ContainsNameDigits = True
            Exit Function
        End If
    Next i
End Function

Private Function IsValidDate(ByVal value As Variant) As Boolean
    Dim parsedDate As Date

    Select Case VarType(value)
        Case vbDate
            parsedDate = CDate(value)
            IsValidDate = (parsedDate >= DateSerial(1900, 1, 1)) And _
                          (parsedDate <= DateSerial(9999, 12, 31))
        Case vbString
            If IsDate(value) Then
                parsedDate = CDate(value)
                IsValidDate = (parsedDate >= DateSerial(1900, 1, 1)) And _
                              (parsedDate <= DateSerial(9999, 12, 31))
            End If
    End Select
End Function
