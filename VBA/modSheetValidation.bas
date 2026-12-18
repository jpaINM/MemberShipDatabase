Public Sub makevalidationForColumns(wsTarget As Worksheet, procedureName As String, ByVal elemCount As Long, ByRef arrayList As Variant, ByRef headerArr As Variant, ByRef headerindexArr As Variant)

    Debug.Print("---入力規則を指定---")
    Dim rng As Range
    Dim i As Long
    For i = 1 To elemCount
        '列ごとの範囲指定 + 入力規則を設定する
        Debug.Print(i & "列")
        Set rng = wsTarget.Range(wsTarget.Cells(4, i), wsTarget.Cells(3003, i))
        Call ApplySingleColumnValidation(procedureName, rng, i, arrayList, headerArr, headerindexArr)
    Next i

End Sub 
    
Private Sub ApplySingleColumnValidation(byVal procedureName As String, ByRef rng As Range, ByVal i As Long, ByRef arrayList As Variant, ByRef headerArr As Variant, ByRef indexArr As Variant)

    Dim header as String
    Dim normalizedHeader As String

    ' セル内改行（LF / CR）を取り除いた文字列でも判定できるようにする
    header = CStr(headerArr(LBound(headerArr) + i - 1))
    normalizedHeader = Replace(Replace(CStr(header), vbCrLf, ""), vbLf, "")
    normalizedHeader = Replace(normalizedHeader, vbCr, "")

    'procedureNameを引数で渡しているが、未使用。今後の利用可能性に備える。
    Select Case True
        Case normalizedHeader = "Status"
            svforStatusofMembershipsofAssociationprfmanaged rng, procedureName
        Case normalizedHeader = "入会順"
            svforNumberofprf rng, procedureName
        Case normalizedHeader = "日左連会員番号"
            svforNumberofNissaren rng, procedureName
        Case normalizedHeader = "会員番号"
            svforNumberofprf rng, procedureName
        Case normalizedHeader = "代表者氏名"
            svforNameConcated rng, procedureName
        Case normalizedHeader = "性"
            svforNames rng, procedureName
        Case normalizedHeader = "名"
            svforNames rng, procedureName
        Case normalizedHeader = "事業所名"
            svforCompanyName rng, procedureName
        Case normalizedHeader = "郵便番号"
            svforPostalCode rng, procedureName
        Case normalizedHeader = "住所"
            svforAdress rng, procedureName
        Case normalizedHeader = "事業所電話番号"
            svforNumbersofCompany rng, procedureName
        Case normalizedHeader = "Fax番号"
            svforNumbersofCompany rng, procedureName
        Case normalizedHeader = "メールアドレス"
            svforEmailAdress rng, procedureName
        Case normalizedHeader = "代表者携帯電話番号"
            svforNumbersofCompany rng, procedureName
        Case IsSpecialSkillHeader(normalizedHeader, procedureName)
            svforStatusofEmploymentofTemporaryImmigrant rng, procedureName
        Case normalizedHeader = "入会年月日"
            svforDate rng, procedureName
        Case normalizedHeader = "退会年月日"
            svforDate rng, procedureName
        Case normalizedHeader = "日左連会員証発行日"
            svforDate rng, procedureName
        Case normalizedHeader = "備考"
            svforNote rng, procedureName
        Case normalizedHeader = "入会登録日"
            svfortimetorequest rng, procedureName
        Case normalizedHeader = "変更登録日"
            svfortimetorequest rng, procedureName
        Case normalizedHeader = "退会登録日"
            svfortimetorequest rng, procedureName
        Case normalizedHeader = "種類"
            svforStatusofMembershipsofCorporateorIndividual rng, procedureName
    End Select
End Sub

Private Function IsSpecialSkillHeader(ByVal header As String, ByVal procedureName As String) As Boolean
    Dim registerFields As Variant
    Dim colNum As Long ' 特定技能外国人受入
    Select Case procedureName
        Case "Register"
            colNum = 10
        Case "Edit"
            colNum = 10
    End Select

    registerFields = GetArraytoRegister()
    IsSpecialSkillHeader = (StrComp(header, CStr(registerFields(LBound(registerFields) + colNum)), vbBinaryCompare) = 0)
End Function

' 各データごとにvalidationを施すprocedure / sv is set Validate in brief
    '都道府県連会員かどうか
    Private Sub svforStatusofMembershipsofAssociationprfmanaged(ByRef rng As Range, ByVal procedureName As String)
        With rng
            With .Validation
                .Delete  ' 既存の入力規則をクリア(重要)
                .Add Type:=xlValidateList, _
                    AlertStyle:=xlValidAlertStop, _
                    Formula1:="Active, Inactive"
                .InCellDropdown = True ' リストのasd
            End With
        End With
    End Sub

    '都道府県連番号および入会順
    Private Sub svforNumberofprf(ByRef rng As Range, ByVal procedureName As String)
        Dim firstCellAddress As String
        Dim formula As String

        firstCellAddress = rng.Cells(1, 1).Address(False, False)
        formula = "=AND(" & _
                  "SUMPRODUCT(--(MID(" & firstCellAddress & ",ROW($1:$100),1)=" & Chr(34) & Chr(34) & ")," & _
                  "--(ROW($1:$100)<=LEN(" & firstCellAddress & ")))=0," & _
                  "SUMPRODUCT(--(ROW($1:$100)<=LEN(" & firstCellAddress & "))," & _
                  "--ISERROR(SEARCH(MID(" & firstCellAddress & ",ROW($1:$100),1)," & _
                  Chr(34) & "0123456789" & Chr(34) & ")))=0," & _
                  "IFERROR(" & firstCellAddress & ">=1,FALSE)," & _
                  "IFERROR(" & firstCellAddress & "=INT(" & firstCellAddress & "),FALSE))"

        With rng
            .NumberFormat = "@"
            With .Validation
                .Delete
                .Add Type:=xlValidateCustom, _
                    AlertStyle:=xlValidAlertStop, _
                    Formula1:=formula
                .ShowError = True
                .ErrorTitle = "入力エラー"
                .ErrorMessage = "半角数字で自然数を入力してください"
            End With
        End With
    End Sub

    '日左連会員番号
    Private Sub svforNumberofNissaren(ByRef rng As Range, ByVal procedureName As String)
        Dim firstCellAddress As String
        firstCellAddress = rng.Cells(1, 1).Address(False, False)

        With rng
            .NumberFormat = "@"   ' 文字列形式(先頭が0の可能性に備える)
            With.Validation
                .Delete
                .Add Type:=xlValidateCustom, _
                    AlertStyle:=xlValidAlertStop, _
                    Formula1:="=AND(LEN(" & firstCellAddress & ")=9," & _
                            "SUMPRODUCT(--ISNUMBER(FIND(MID(" & firstCellAddress & ",ROW($1:$9),1)," & Chr(34) & "0123456789" & Chr(34) & ")))=9," & _
                            "ISERROR(SEARCH(" & Chr(34) & " " & Chr(34) & "," & firstCellAddress & "))," & _
                            "ISERROR(SEARCH(" & Chr(34) & "　" & Chr(34) & "," & firstCellAddress & "))," & _
                            "ISERROR(SEARCH(CHAR(10)," & firstCellAddress & "))," & _
                            "ISERROR(SEARCH(CHAR(13)," & firstCellAddress & ")))" '空白禁止、全角数字禁止、改行禁止、数字0~9の9桁。
                .ShowError = True
                .ErrorTitle = "入力エラー"
                .ErrorMessage = "数字0~9の9桁を半角で入力して下さい。（改行もNG）"
            End With
        End With
    End Sub

    '代表者名
    Private Sub svforNameConcated(ByRef rng As Range, ByVal procedureName As String)
        rng.Locked = True ' 自分で入力しない
    End Sub

    ' 性・名の入力
    Private Sub svforNames(ByRef rng As Range, ByVal procedureName As String)
        Dim firstCellAddress As String
        Dim f As String

        firstCellAddress = rng.Cells(1, 1).Address(False, False)
        f = "=AND(LEN(" & firstCellAddress & ")>0," & _
            "ISERROR(SEARCH(CHAR(44)," & firstCellAddress & "))," & _
            "ISERROR(SEARCH(" & Chr(34) & " " & Chr(34) & "," & firstCellAddress & "))," & _
            "ISERROR(SEARCH(" & Chr(34) & "　" & Chr(34) & "," & firstCellAddress & "))," & _
            "ISERROR(SEARCH(CHAR(10)," & firstCellAddress & "))," & _
            "ISERROR(SEARCH(CHAR(13)," & firstCellAddress & "))," & _
            "SUMPRODUCT(--(ROW($1:$255)<=LEN(" & firstCellAddress & "))," & _
            "--ISNUMBER(FIND(MID(" & firstCellAddress & ",ROW($1:$255),1)," & _
            Chr(34) & "0123456789０１２３４５６７８９" & Chr(34) & ")))=0)"

        With rng
            .NumberFormat = "@"
            With .Validation
                .Delete
                .Add Type:=xlValidateCustom, _
                    AlertStyle:=xlValidAlertStop, _
                    Formula1:=f
                .ShowError = True
                .ErrorTitle = "入力エラー"
                .ErrorMessage = "姓・名にカンマ・空白・改行・数字は入力できません。"
            End With
        End With
    End Sub

    '事業所名
    Private Sub svforCompanyName(ByRef rng As Range, ByVal procedureName As String)
        Dim firstCellAddress As String
        firstCellAddress = rng.Cells(1, 1).Address(False, False)

        With rng
            With .Validation
                .Delete
                .Add Type:=xlValidateCustom, _
                    AlertStyle:=xlValidAlertStop, _
                    Formula1:="=AND(ISERROR(SEARCH(CHAR(44)," & firstCellAddress & ")),ISERROR(SEARCH(CHAR(10)," & firstCellAddress & ")),ISERROR(SEARCH(CHAR(13)," & firstCellAddress & ")))"
                .IgnoreBlank = True
                .ShowError = True
                .ErrorTitle = "入力エラー"
                .ErrorMessage = "改行とカンマは入力できません。"
            End With
        End With
    End Sub

    '郵便番号
    Private Sub svforPostalCode(ByRef rng As Range, ByVal procedureName As String)
        Dim firstCellAddress As String
        Dim formula As String

        firstCellAddress = rng.Cells(1, 1).Address(False, False)
        formula = "=AND(LEN(" & firstCellAddress & ")=7," & _
                  "SUMPRODUCT(--ISNUMBER(FIND(MID(" & firstCellAddress & _
                  ",ROW($1:$7),1)," & Chr(34) & "0123456789" & Chr(34) & "))) = 7)"

        With rng
            .NumberFormat = "@"
            With .Validation
                .Delete
                .Add Type:=xlValidateCustom, _
                    AlertStyle:=xlValidAlertStop, _
                    Formula1:=formula
                .IgnoreBlank = True
                .ShowError = True
                .ErrorTitle = "入力エラー"
                .ErrorMessage = "郵便番号は半角数字7桁で入力してください。"
            End With
        End With
    End Sub

    ' 住所
    Private Sub svforAdress(ByRef rng As Range, ByVal procedureName As String)
        Dim firstCellAddress As String
        firstCellAddress = rng.Cells(1, 1).Address(False, False)

        With rng
            With .Validation
                .Delete
                .Add Type:=xlValidateCustom, _
                    AlertStyle:=xlValidAlertStop, _
                    Formula1:="=AND(ISERROR(SEARCH(CHAR(44)," & firstCellAddress & ")),ISERROR(SEARCH(CHAR(10)," & firstCellAddress & ")),ISERROR(SEARCH(CHAR(13)," & firstCellAddress & ")))"
                .IgnoreBlank = True
                .ShowError = True
                .ErrorTitle = "入力エラー"
                .ErrorMessage = "改行とカンマは入力できません。"
            End With
        End With
    End Sub

    '会社・代表者の電話番号, FAX番号
    Private Sub svforNumbersofCompany(ByRef rng As Range, ByVal procedureName As String)
        Dim firstCellAddress As String
        Dim formula As String

        firstCellAddress = rng.Cells(1, 1).Address(False, False)
        formula = "=AND(LEN(" & firstCellAddress & ")>0," & _
                  "ISERROR(SEARCH(" & Chr(34) & "-" & Chr(34) & "," & firstCellAddress & "))," & _
                  "ISERROR(SEARCH(" & Chr(34) & " " & Chr(34) & "," & firstCellAddress & "))," & _
                  "ISERROR(SEARCH(" & Chr(34) & "　" & Chr(34) & "," & firstCellAddress & "))," & _
                  "ISERROR(SEARCH(CHAR(10)," & firstCellAddress & "))," & _
                  "ISERROR(SEARCH(CHAR(13)," & firstCellAddress & "))," & _
                  "SUMPRODUCT(--(ROW($1:$255)<=LEN(" & firstCellAddress & "))," & _
                  "--ISERROR(FIND(MID(" & firstCellAddress & ",ROW($1:$255),1)," & _
                  Chr(34) & "0123456789" & Chr(34) & ")))=0)"

        With rng
            .NumberFormat = "@"
            With .Validation
                .Delete
                .Add Type:=xlValidateCustom, _
                    AlertStyle:=xlValidAlertStop, _
                    Formula1:=formula
                .IgnoreBlank = True
                .ShowError = True
                .ErrorTitle = "入力エラー"
                .ErrorMessage = "電話番号はハイフンなし・半角数字で入力してください"
            End With
        End With
    End Sub

    ' Email Adrress
    Private Sub svforEmailAdress(ByRef rng As Range, ByVal procedureName As String)
        Dim firstCellAddress As String
        Dim formula As String

        firstCellAddress = rng.Cells(1, 1).Address(False, False)
        formula = "=AND(LEN(" & firstCellAddress & ")>0," & _
                  "ISNUMBER(SEARCH(" & Chr(34) & "@" & Chr(34) & "," & firstCellAddress & "))," & _
                  "ISERROR(SEARCH(CHAR(44)," & firstCellAddress & "))," & _
                  "ISERROR(SEARCH(" & Chr(34) & " " & Chr(34) & "," & firstCellAddress & "))," & _
                  "ISERROR(SEARCH(" & Chr(34) & "　" & Chr(34) & "," & firstCellAddress & "))," & _
                  "ISERROR(SEARCH(CHAR(10)," & firstCellAddress & "))," & _
                  "ISERROR(SEARCH(CHAR(13)," & firstCellAddress & "))," & _
                  "LENB(" & firstCellAddress & ")=LEN(" & firstCellAddress & "))"

        With rng
            .NumberFormat = "@"
            With .Validation
                .Delete
                .Add Type:=xlValidateCustom, _
                    AlertStyle:=xlValidAlertStop, _
                    Formula1:=formula
                .IgnoreBlank = True
                .ShowError = True
                .ErrorTitle = "入力エラー"
                .ErrorMessage = "半角メールアドレスを@付きで入力してください。空白・改行・カンマは不可です。"
            End With
        End With
    End Sub

    '特定技能外国人の雇用
    Private Sub svforStatusofEmploymentofTemporaryImmigrant(ByRef rng As Range, ByVal procedureName As String)
        Dim firstCellAddress As String

        firstCellAddress = rng.Cells(1, 1).Address(False, False)
        rng.Font.Size = 11

        With rng.Validation
            .Delete
            .Add Type:=xlValidateCustom, _
                AlertStyle:=xlValidAlertStop, _
                Formula1:="=ISLOGICAL(" & firstCellAddress & ")"
            .IgnoreBlank = True
            .ShowError = True
            .ErrorTitle = "入力エラー"
            .ErrorMessage = "TRUEまたはFALSE以外の値は入力できません"
        End With

        rng.CellControl.SetCheckbox
    End Sub

    ' 入会日・退会日・日左連会員証発行日
    Private Sub svforDate(ByRef rng As Range, ByVal procedureName As String)
        With rng
            .NumberFormat = "yyyy/mm/dd"

            With .Validation
                .Delete
                .Add Type:=xlValidateDate, _
                    AlertStyle:=xlValidAlertStop, _
                    Operator:=xlBetween, _
                    Formula1:="=DATE(1900,1,1)", _
                    Formula2:="=DATE(9999,12,31)"
                .ShowError = True
                .ErrorTitle = "入力エラー"
                .ErrorMessage = "日付を yyyy/mm/dd 形式で入力してください"
            End With
        End With
    End Sub

    '備考
    Private Sub svforNote(ByRef rng As Range, ByVal procedureName As String)
        Dim firstCellAddress As String

        firstCellAddress = rng.Cells(1, 1).Address(False, False)
        With rng.Validation
            .Delete
            .Add Type:=xlValidateCustom, _
                AlertStyle:=xlValidAlertStop, _
                Formula1:="=ISERROR(SEARCH(CHAR(44)," & firstCellAddress & "))"
            .IgnoreBlank = True
            .ShowError = True
            .ErrorTitle = "入力エラー"
            .ErrorMessage = "カンマは入力できません。"
        End With
    End Sub

    '登録日時・編集日時・deactivateした日時
    Private Sub svfortimetorequest(ByRef rng As Range, ByVal procedureName As String)
        With rng
            .NumberFormat = "yyyy/mm/dd/hh:mm:ss"

            With .Validation
                .Delete
                .Add Type:=xlValidateDate, _
                    AlertStyle:=xlValidAlertStop, _
                    Operator:=xlBetween, _
                    Formula1:="=DATE(1900,1,1)", _
                    Formula2:="=DATE(9999,12,31)+TIME(23,59,59)"
            End With
        End With
    End Sub

    Private Sub svforStatusofMembershipsofCorporateorIndividual(ByRef rng As Range, ByVal procedureName As String)
        With rng
            With .Validation
                .Delete  ' 既存の入力規則をクリア(重要)
                .Add Type:=xlValidateList, _
                    AlertStyle:=xlValidAlertStop, _
                    Formula1:="法人,個人"
                .InCellDropdown = True ' リストのasd
                .IgnoreBlank = True
                .ShowError = True
                .ErrorTitle = "種類の入力エラー"
                .ErrorMessage = "種類は「法人」または「個人」を選択してください。"
            End With
        End With
    End Sub
