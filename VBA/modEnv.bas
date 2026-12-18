' 標準モジュール名：modConfig
Option Explicit

' 登録用シート作成時
Public Function GetArraytoRegister() As Variant
    Dim GetFieldNames As Variant
    GetFieldNames = Array( _
        "事業所名", _
        "種類", _
        "郵便番号", _
        "住所", _
        "事業所電話番号", _
        "Fax番号", _
        "メールアドレス", _
        "性", _
        "名", _
        "代表者携帯電話番号", _
        "特定技能外国人受入", _
        "会員番号", _
        "入会年月日", _
        "日左連会員番号", _
        "日左連会員証発行日", _
        "備考" _
    )
    GetArraytoRegister = GetFieldNames
End Function

' 編集用シート作成時
Public Function GetArraytoEdit() As Variant
    Dim GetFieldNames As Variant
    GetFieldNames = Array( _
        "事業所名", _
        "種類", _
        "郵便番号", _
        "住所", _
        "事業所電話番号", _
        "Fax番号", _
        "メールアドレス", _
        "性", _
        "名", _
        "代表者携帯電話番号", _
        "特定技能外国人受入", _
        "会員番号", _
        "日左連会員番号", _
        "備考" _
    )
    '"入会順", _はスキップ'
    GetArraytoEdit = GetFieldNames
End Function

' 削除用シート作成時
Public Function GetArraytoDelete() As Variant
    Dim GetFieldNames As Variant
    GetFieldNames = Array( _
        "事業所名", _
        "退会年月日", _
        "会員番号", _
        "日左連会員番号" _
    )
    GetArraytoDelete = GetFieldNames
End Function
