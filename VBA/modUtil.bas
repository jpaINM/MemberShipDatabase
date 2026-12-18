Attribute VB_Name = "modUtil"
Option Explicit

'====================================================================
' シートの作成
'====================================================================
Function MakeSheet(byVal sheetName As String) As Worksheet
    Dim ws As Worksheet
    Dim isExist As Boolean

    ' 既存シートの存在確認
    On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(sheetName)
        isExist = (Not ws Is Nothing)
    On Error GoTo 0

    ' シートがなかった場合は新しく作成する
    If Not isExist Then
        ' 一番後ろにシートを追加する場合
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = sheetName
    Else
        ThisWorkbook.Activate
        ws.Activate
    End If
    ' 関数を抜けるときにシートオブジェクトを返す
    Set MakeSheet = ws

End Function

'====================================================================
' Clear cell contents, fills, borders, validation, and checkboxes while preserving layout
'====================================================================
Public Sub ClearSheetContents(ByVal targetSheet As Worksheet)
    Dim validationCells As Range
    Dim validationCell As Range
    Dim validationLookupError As Long
    Dim validationFormula As String
    Dim previousEventsState As Boolean
    Dim savedErrorNumber As Long
    Dim savedErrorSource As String
    Dim savedErrorDescription As String

    previousEventsState = Application.EnableEvents
    On Error GoTo CleanUp
    Application.EnableEvents = False

    Err.Clear
    On Error Resume Next
    Set validationCells = targetSheet.Cells.SpecialCells(xlCellTypeAllValidation)
    validationLookupError = Err.Number
    On Error GoTo CleanUp

    If validationLookupError <> 0 And validationLookupError <> 1004 Then
        Err.Raise validationLookupError, "ClearSheetContents", _
                  "Could not locate worksheet data validation."
    End If
    Err.Clear

    If Not validationCells Is Nothing Then
        For Each validationCell In validationCells.Cells
            If validationCell.Validation.Type = xlValidateCustom Then
                validationFormula = validationCell.Validation.Formula1
                If InStr(1, validationFormula, "ISLOGICAL(", vbTextCompare) > 0 Then
                    ' Cell controls created by SetCheckbox are removed by clearing the cell.
                    validationCell.Clear
                End If
            End If
        Next validationCell
    End If

    targetSheet.Cells.ClearContents
    targetSheet.Cells.Interior.Pattern = xlNone
    targetSheet.Cells.Borders.LineStyle = xlNone

    Set validationCells = Nothing
    Err.Clear
    On Error Resume Next
    Set validationCells = targetSheet.Cells.SpecialCells(xlCellTypeAllValidation)
    validationLookupError = Err.Number
    On Error GoTo CleanUp

    If validationLookupError <> 0 And validationLookupError <> 1004 Then
        Err.Raise validationLookupError, "ClearSheetContents", _
                  "Could not locate worksheet data validation."
    End If

    Err.Clear
    If Not validationCells Is Nothing Then validationCells.Validation.Delete

CleanUp:
    savedErrorNumber = Err.Number
    savedErrorSource = Err.Source
    savedErrorDescription = Err.Description
    On Error GoTo 0
    Application.EnableEvents = previousEventsState
    If savedErrorNumber <> 0 Then
        Err.Raise savedErrorNumber, savedErrorSource, savedErrorDescription
    End If
End Sub

'====================================================================
' 入力範囲の外枠を実線、内側を細い点線にする
'====================================================================
Public Sub ApplyInputBorders(ByVal targetRng As Range)
    With targetRng
        ' 外枠は細い実線
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlThin
        
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlThin
        
        .Borders(xlEdgeLeft).LineStyle = xlContinuous
        .Borders(xlEdgeLeft).Weight = xlThin
        
        .Borders(xlEdgeRight).LineStyle = xlContinuous
        .Borders(xlEdgeRight).Weight = xlThin
        
        ' 内側の格子は細い点線
        .Borders(xlInsideHorizontal).LineStyle = xlDot
        .Borders(xlInsideHorizontal).Weight = xlHairline
        
        .Borders(xlInsideVertical).LineStyle = xlDot
        .Borders(xlInsideVertical).Weight = xlHairline
    End With
End Sub

'====================================================================
'選択範囲で中央揃えする（非結合）
'====================================================================
Public Sub CenterAcrossRange(ByVal rng As Range)
    With rng
        .HorizontalAlignment = xlCenterAcrossSelection
        .VerticalAlignment = xlCenter
    End With
End Sub

'====================================================================
'選択範囲で列幅を指定する
'====================================================================
Public Sub SetColumnWidths(ByVal rng As Range, ByVal headerName As String)
    If rng Is Nothing Then Exit Sub

    With rng
        .VerticalAlignment = xlCenter

        Select Case headerName
            Case "事業所名"
                .ColumnWidth = 32
            Case "会員番号", "日左連会員番号"
                .ColumnWidth = 16
            Case "性", "名"
                .ColumnWidth = 10.2
            Case "郵便番号","種類"
                .ColumnWidth = 16 '9.55
            Case "住所"
                .ColumnWidth = 44
            Case "事業所電話番号", "Fax番号"
                .ColumnWidth = 16
            Case "メールアドレス"
                .ColumnWidth = 22.82
            Case "代表者携帯電話番号", "特定技能外国人受入", "日左連会員証発行日", "入会年月日","退会日"
                .ColumnWidth = 21
            Case "備考"
                .ColumnWidth = 48
            Case Else
                .Columns.AutoFit
        End Select
    End With
End Sub

'====================================================================
' ボタンを作成する
'====================================================================
Public Function createButton(ByVal targetSheet As Worksheet, ByVal previousProcedureName As String) As Shape
    Dim ws As Worksheet
    Dim rng As Range
    Dim shp As Shape
    Dim buttonText As String
    Dim actionName As String
    Dim fillColor As Long
    Const H_MARGIN As Single = 5   ' 左右の余白(pt)
    Const V_MARGIN As Single = 5   ' 上下の余白(pt)

    Select Case previousProcedureName
        Case "Register"
            buttonText = "登録する"
            actionName = "RegisterMembership"
            fillColor = RGB(74, 111, 214)    ' 明るめのブルー
        Case "Edit"
            buttonText = "更新する"
            actionName = "EditMembership"
            fillColor = RGB(54, 133, 166)     ' 青緑
        Case "Delete"
            buttonText = "退会の登録をする"
            actionName = "DeActivateMembership"
            fillColor = RGB(180, 70, 82)     ' 深めの赤
        Case Else
            Err.Raise vbObjectError + 1000, "createButton", _
                      "未対応の処理名です: " & previousProcedureName
    End Select
    
    Set ws = targetSheet
    Set rng = ws.Range("B1")
    
    ws.Rows(1).RowHeight = 40
    
    ' 既存の同名ボタンがあれば削除(再実行用)
    On Error Resume Next
    ws.Shapes("btnRun").Delete
    On Error GoTo 0
    
    Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, _
        rng.Left + H_MARGIN, rng.Top + V_MARGIN, _
        rng.Width - H_MARGIN * 2, rng.Height - V_MARGIN * 2)
    
    With shp
        .Name = "btnRun"
        .OnAction = actionName
        .Placement = xlMove
        .Adjustments(1) = 0.3
        
        ' ほんのりグラデーション(差を小さくして軽く)
        .Fill.Visible = msoTrue
        .Fill.TwoColorGradient msoGradientHorizontal, 1
        .Fill.ForeColor.RGB = ShadeColor(fillColor, 0.1)
        .Fill.BackColor.RGB = ShadeColor(fillColor, -0.05)
        
        ' 縁取りは薄めの同系色
        .Line.Visible = msoTrue
        .Line.ForeColor.RGB = ShadeColor(fillColor, -0.2)
        .Line.Weight = 1
        
        ' 影は薄く小さく
        With .Shadow
            .Visible = msoTrue
            .Style = msoShadowStyleOuterShadow
            .ForeColor.RGB = RGB(0, 0, 0)
            .Transparency = 0.75
            .Blur = 3
            .OffsetX = 0
            .OffsetY = 1
        End With
        
        With .TextFrame2
            .AutoSize = msoAutoSizeNone
            .WordWrap = msoFalse
            .MarginTop = 0: .MarginBottom = 0
            .MarginLeft = 0: .MarginRight = 0
            .HorizontalAnchor = msoAnchorCenter
            .VerticalAnchor = msoAnchorMiddle
            With .TextRange
                .Text = buttonText
                With .ParagraphFormat
                    .Alignment = msoAlignCenter
                    .SpaceBefore = 0
                    .SpaceAfter = 0
                    .FirstLineIndent = 0
                    .LeftIndent = 0
                End With
                .Font.Name = "Noto Sans JP"
                .Font.Size = 14
                .Font.Bold = msoTrue
                .Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
            End With
        End With
    End With
    Set createButton = shp
End Function

' 色を明るく(+)/暗く(-)する。amount は -1.0?1.0
Private Function ShadeColor(ByVal c As Long, ByVal amount As Double) As Long
    Dim r As Long, g As Long, b As Long
    r = c Mod 256
    g = (c \ 256) Mod 256
    b = (c \ 65536) Mod 256
    
    If amount >= 0 Then
        r = r + (255 - r) * amount
        g = g + (255 - g) * amount
        b = b + (255 - b) * amount
    Else
        r = r * (1 + amount)
        g = g * (1 + amount)
        b = b * (1 + amount)
    End If
    ShadeColor = RGB(r, g, b)
End Function

'====================================================================
' ArrayListの内容をデバッグ出力する
'====================================================================
Public Sub DebugPrintArrayList(ByVal targetList As Variant)
    ' リストが空、またはNothingの場合は処理しない
    If IsEmpty(targetList) Then
        Debug.Print "リストがNothingです。"
        Exit Sub
    End If
    
    Debug.Print "=== ArrayList ==="
    
    ' パターン1: For Each を使う場合（シンプルでおすすめ）
    Dim item As Variant
    Dim i As Long
    i = 0
    
    If IsArray(targetList) Then
        For Each item In targetList
            Debug.Print "Index(" & i & ") = " & item
            i = i + 1
        Next item
    Else
        Debug.Print "Index(0) = " & targetList
    End If
    
    Debug.Print "=== デバッグ終了 ==="
End Sub

'====================================================================
' GetSpecifiedRangeで取得したrange1, 2を、SetPulldownFromRangeに渡すことで、
' 別シートの範囲を参照するプルダウンを作成できる
'====================================================================
Function GetSpecifiedRange(wb As Workbook, sheetName As String, startRow As Long, startCol As Long, endRow As Long, endCol As Long) As Range
    On Error GoTo ErrorHandler
    
    Dim ws As Worksheet
    Set ws = wb.Sheets(sheetName)
    
    ' ブックとシートをアクティブにする
    wb.Activate
    ws.Activate
    
    ' 指定されたセル範囲（From - To）を変数にセットして選択する
    Dim targetRng As Range
    Set targetRng = ws.Range(ws.Cells(startRow, startCol), ws.Cells(endRow, endCol))
    targetRng.Select
    
    ' 範囲オブジェクトを返り値として設定
    Set GetSpecifiedRange = targetRng
    Exit Function

    ErrorHandler:
        MsgBox "指定されたシートまたは範囲に誤りがあります: " & sheetName, vbExclamation, "エラー"
        Set GetSpecifiedRange = Nothing
End Function

Function SetPulldownFromRange(sourceRng As Range, targetCell As Range)
    On Error GoTo ErrorHandler
    
    ' 設定先の入力規則を一度リセット（エラー防止）
    targetCell.Validation.Delete
    
    ' range1（sourceRng）の範囲をソースにして、range2（targetCell）にプルダウンを設定
    ' ※ External:=True を使うことで、別のシートの範囲であっても正しく参照できます
    With targetCell.Validation
        .Add Type:=xlValidateList, _
             AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, _
             Formula1:="=" & sourceRng.Address(External:=True)
             
        ' ドロップダウンの矢印を表示する
        .InCellDropdown = True
    End With
    
End Function

' リストを使って入力する用
Function SetPulldownFromList(listItems As Variant, targetCell As Range)
    On Error GoTo ErrorHandler
    
    Dim formulaStr As String
    
    ' 渡されたものが「配列」か「文字列（カンマ区切りなど）」かで処理を分ける
    If IsArray(listItems) Then
        ' 配列で渡された場合は、Join関数でカンマ区切りの文字列に結合する
        formulaStr = Join(listItems, ",")
    Else
        ' すでにカンマ区切りの文字列などで渡された場合
        formulaStr = CStr(listItems)
    End If
    
    ' 設定先の入力規則を一度リセット（エラー防止）
    targetCell.Validation.Delete
    
    ' プルダウンを設定する
    With targetCell.Validation
        .Add Type:=xlValidateList, _
             AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, _
             Formula1:=formulaStr
             
        ' ドロップダウンの矢印を表示する
        .InCellDropdown = True
    End With
    
    Exit Function

ErrorHandler:
    MsgBox "プルダウンの設定に失敗しました: " & Err.Description, vbExclamation, "エラー"
End Function

Function CreateOneDimentionalArray(arr as Variant, colIndex As Long)As Variant
    Dim colA() As Variant
    Dim i As Long, rCount As Long

    rCount = UBound(arr, 1) ' 2次元配列の行数を取得
    ReDim colA(1 To rCount)

    For i = 1 To rCount
        colA(i) = arr(i, colIndex)
    Next i
    CreateOneDimentionalArray = colA
End Function

' 1元配列と2元配列のn行目を照合して、マッチするindexを返す。
Public Function GetMatchedColumnIndexes(ByVal arrayList As Variant, byVal regfields As Variant) As Long()
    Dim resultCols() As Long
    Dim i As Long, c As Long
    Dim rStart As Long, cStart As Long, cEnd As Long
    Dim matchedCol As Long

    ' 配列が空・未初期化の場合のガード
    If Not IsArray(arrayList) Then
        ReDim resultCols(0 To 0)
        resultCols(0) = -1
        GetMatchedColumnIndexes = resultCols
        Exit Function
    End If

    rStart = LBound(arrayList, 1) ' 通常は 1
    cStart = LBound(arrayList, 2) ' 通常は 1
    cEnd = UBound(arrayList, 2)

    ReDim resultCols(LBound(regFields) To UBound(regFields))

    For i = LBound(regFields) To UBound(regFields)
        matchedCol = -1 ' 一致しなかった場合の値（未ヒット）

        For c = cStart To cEnd
            If CStr(arrayList(rStart, c)) = CStr(regFields(i)) Then
                matchedCol = c
                Exit For ' 最初に一致した列番号を採用
            End If
        Next c

        resultCols(i) = matchedCol
    Next i

    GetMatchedColumnIndexes = resultCols
End Function


