Attribute VB_Name = "modShtRegister"
Option Explicit

Sub makeNewSheettoRegister()

    Application.ScreenUpdating = False    ' 画面の描画を停止
    Application.Calculation = xlCalculationManual ' 自動計算を停止

'Dimension
    Dim wsTarget As Worksheet, wsList As Worksheet
    Dim sheetName As String, procedureName As String, columnIndex As Long
    Dim lastCol As Long, lastRow As Long
    Dim arrayList As Variant, regFields as Variant, columnIndexArr As Variant
    Dim rng As Range, rngtolayout As Range, buttonShape As Shape
    Dim i As Long, j As Long, k As Long, elemcount as Long

' First, Set the procedure name for each case
    procedureName = "Register" 

    Select Case True
        Case  procedureName = "Register"
            sheetName = "新規会員登録"
            regFields = GetArraytoRegister()
        Case  procedureName = "Edit"
            sheetName = "会員情報の編集"
            regFields = GetArraytoEdit()
        Case  procedureName = "Delete"
            sheetName = "退会登録"
            regFields = GetArraytoDelete()
    End Select

'sheet情報を作成
    Set wsTarget = MakeSheet(sheetName)
    ClearSheetContents wsTarget
    wsTarget.Cells.Font.Name = "Noto Sans JP"

    Set wsList = ThisWorkbook.Worksheets("リスト")
    lastCol = wsList.Cells(1, wsList.Columns.Count).End(xlToLeft).Column

' Arrayの用意
    Debug.Print "lastCol : " & lastcol
    arrayList = wsList.Range(wsList.Cells(1, 1), wsList.Cells(1, lastCol)).Value
    DebugPrintArrayList arrayList   ' confirm list at immidiate window

    elemCount = UBound(regFields) - LBound(regFields) + 1
    columnIndexArr = getMatchedColumnIndexes(arrayList, regFields)

'sheetの編集
    Set rng = wsTarget.Cells(1, 1) ' 1
        with rng
            .Value = sheetName
            .Interior.Color = RGB(253, 216, 104) ' #FDD868 の背景色
            With.Font
                .Size = 24
                .Bold = True
                .Color = RGB(30, 30, 30)' 文字色（必要に応じて変更してください）
            End With
        End With

    '3行目以降に入力枠を作る
    Set rng = wsTarget.range(wsTarget.Cells(3, 1), wsTarget.Cells(3003, elemCount)) 
    applyInputBorders rng

    '3行目にヘッダ
    Set rng = wsTarget.range(wsTarget.Cells(3, 1), wsTarget.Cells(3, elemCount)) 
        With rng
            .Font.Size = 12
            .Font.Bold = True   
            .Interior.Color = RGB(255, 255, 249)
        End With

        For i = LBound(regFields) To UBound(regFields)
            columnIndex = i - LBound(regFields) + 1
            rng.Cells(1, columnIndex).Value = regFields(i)
            SetColumnWidths rng.Cells(1, columnIndex), CStr(regFields(i))
        Next i

    'データの入力規則を確定させる。
    call makevalidationForColumns(wsTarget, procedureName, elemCount, arrayList, regFields, columnIndexArr)

    'セルのレイアウトや注記の記載

        '代表者名の補足
        set rngtolayout = wsTarget.Range("H2") ' 2行目の3?4列
        rngtolayout.Cells(1, 1).Value = "代表者名"
        set rngtolayout = wsTarget.Range("H2:I2") ' 2行目の3?4列
        centerAcrossRange rngtolayout
        With rngtolayout
            .Interior.Color = RGB(229, 233, 255) ' #E5E9FF の背景色
            With.Font
                .Size = 12
                .Bold = True
                .Color = RGB(30, 30, 30)' 文字色（必要に応じて変更してください）
            End With
        End With

        '日付入力時の注意書き
        set rngtolayout = wsTarget.Range("L2")
        rngtolayout.Cells(1, 1).Value = "自団体"
        set rngtolayout = wsTarget.Range("L2:M2") ' 2行目の12?13列
        centerAcrossRange rngtolayout
        With rngtolayout
            .Interior.Color = RGB(229, 233, 255) ' #E5E9FF の背景色
            With.Font
                .Size = 12
                .Bold = True
                .Color = RGB(30, 30, 30)' 文字色（必要に応じて変更してください）
            End With
        End With

        set rngtolayout = wsTarget.Range("N2")
        rngtolayout.Cells(1, 1).Value = "日左連"
        set rngtolayout = wsTarget.Range("N2:O2") ' 2行目の14?15列
        centerAcrossRange rngtolayout
        With rngtolayout
            .Interior.Color = RGB(253, 216, 104) ' #FDD868 の背景色
            With.Font
                .Size = 12
                .Bold = True
                .Color = RGB(30, 30, 30)' 文字色（必要に応じて変更してください）
            End With
        End With

'Buttonの作成
    Set buttonShape = createButton(wsTarget, procedureName)

'画面表示を戻す。
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic

End Sub