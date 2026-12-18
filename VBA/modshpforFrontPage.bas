Attribute VB_Name = "modshpforFrontPage"
Option Explicit

Private Const CELL_W As Double = 48
Private Const CELL_H As Double = 15
Private Const CELLS_WIDE As Long = 3
Private Const CELLS_TALL As Long = 3

Public Function makingRectangleButtons()

    Dim wsTarget As Worksheet
    Dim ws As Worksheet
    Dim shapeIndex As Long

    For Each ws In ThisWorkbook.Worksheets
        If ws.Name = "フロントページ" Then
            Set wsTarget = ws
            Exit For
        End If
    Next ws

    If wsTarget Is Nothing Then
        Set wsTarget = ThisWorkbook.Worksheets.Add( _
                       After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        wsTarget.Name = "フロントページ"
    End If

    For shapeIndex = wsTarget.Shapes.Count To 1 Step -1
        wsTarget.Shapes(shapeIndex).Delete
    Next shapeIndex

    ' Add new buttons here and define each button in GetShapeSettings below.
    CreateRectangle "Register", ws:=wsTarget
    CreateRectangle "Delete", ws:=wsTarget
    CreateRectangle "Edit", ws:=wsTarget
    CreateRectangle "View", ws:=wsTarget
End Function

'==========================================================
' 図形(長方形)を作成するメイン処理
' procedureName : 設定を決めるキー(Select Caseで分岐)
'==========================================================
Public Sub CreateRectangle(ByVal procedureName As String, _
                           Optional ByVal anchorCell As String = "", _
                           Optional ByVal ws As Worksheet = Nothing)

    Dim caption As String
    Dim fillColor As Long
    Dim fontColor As Long
    Dim actionName As String
    Dim defaultCell As String
    Dim rngAnchor As Range
    Dim shp As Shape
    Dim shapeName As String
    Dim shapeLeft As Double
    Dim shapeTop As Double

    If ws Is Nothing Then Set ws = ActiveSheet

    ' 設定を取得(ここを変更・拡張する)
    If Not GetShapeSettings(procedureName, caption, fillColor, fontColor, actionName, defaultCell) Then
        MsgBox "未定義のprocedureNameです: " & procedureName, vbExclamation
        Exit Sub
    End If

    If anchorCell = "" Then anchorCell = defaultCell

    On Error GoTo InvalidAnchor
    Set rngAnchor = ws.Range(anchorCell)
    If rngAnchor.Cells.CountLarge <> 1 Then GoTo InvalidAnchor
    shapeLeft = rngAnchor.Left
    shapeTop = rngAnchor.Top
    On Error GoTo 0

    ' 同名の図形があれば削除(重複防止)
    shapeName = "shp_" & procedureName
    On Error Resume Next
    ws.Shapes(shapeName).Delete
    On Error GoTo 0

    ' 長方形を作成
    Set shp = ws.Shapes.AddShape(msoShapeRectangle, shapeLeft, shapeTop, _
                                 CELL_W * CELLS_WIDE, CELL_H * CELLS_TALL)

    With shp
        .Name = shapeName
        .Placement = xlMove
        .Fill.ForeColor.RGB = fillColor           ' 背景色
        .Line.Visible = msoFalse                  ' 枠線なし
        .OnAction = actionName                    ' クリック時に実行するマクロ

        With .TextFrame2
            .TextRange.Text = caption             ' 表示テキスト
            .TextRange.Font.Name = "Noto Sans JP"
            .TextRange.Font.Fill.ForeColor.RGB = fontColor
            .TextRange.Font.Size = 12
            .TextRange.ParagraphFormat.Alignment = msoAlignCenter
            .VerticalAnchor = msoAnchorMiddle
        End With
    End With
    Exit Sub

InvalidAnchor:
    On Error GoTo 0
    MsgBox "セル番地が不正です: " & anchorCell, vbExclamation
End Sub

'==========================================================
' procedureNameごとの設定(ここだけ編集すればOK)
' 戻り値: 定義があればTrue
'==========================================================
Private Function GetShapeSettings(ByVal procedureName As String, _
                                  ByRef caption As String, _
                                  ByRef fillColor As Long, _
                                  ByRef fontColor As Long, _
                                  ByRef actionName As String, _
                                  ByRef defaultCell As String) As Boolean

    GetShapeSettings = True
    fontColor = RGB(255, 255, 255)   ' デフォルトは白文字

    Select Case procedureName
        Case "Register"
            caption = "新規登録"
            fillColor = RGB(253, 216, 104) ' yellow
            fontColor = RGB(30, 30, 30)    ' 文字色
            actionName = "OnClick_Register"
            defaultCell = "B2"

        Case "Delete"
            caption = "退会登録"
            fillColor = RGB(218, 241, 243) ' light blue
            fontColor = RGB(30, 30, 30)    ' 文字色
            actionName = "OnClick_Delete"
            defaultCell = "F2"

        Case "Edit"
            caption = "編集"
            fillColor = RGB(218, 241, 213) ' Green
            fontColor = RGB(30, 30, 30)    ' 文字色
            actionName = "OnClick_Edit"
            defaultCell = "B8"

        Case "View"
            caption = "リスト表示"
            fillColor = RGB(229, 233, 255) ' Green
            fontColor = RGB(30, 30, 30)    ' 文字色
            actionName = "OnClick_View"
            defaultCell = "F8"

        Case Else
            GetShapeSettings = False
    End Select
End Function

' Add the button's actual operation to each handler.
Public Sub OnClick_Register()
    makeNewSheettoRegister
End Sub

Public Sub OnClick_Delete()
    makeNewSheettoDelete
End Sub

Public Sub OnClick_Edit()
    makeNewSheettoEdit
End Sub

Public Sub OnClick_View()
    ' To Do : add the new procedure for viewing the list
End Sub

Public Sub OnClick_activate()
    Dim hasError As Boolean
        hasError = CheckSheetValues()

        If hasError Then
            Exit Sub
        End If
End Sub

Public Sub OnClick_update()
    Dim hasError As Boolean
        hasError = CheckSheetValues()

        If hasError Then
            Exit Sub
        End If
End Sub

Public Sub OnClick_deactivate()
    Dim hasError As Boolean
        hasError = CheckSheetValues()

        If hasError Then
            Exit Sub
        End If
End Sub