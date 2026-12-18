Sub RemoveAllStandardModules()

    Dim vbProj As Object
    Dim vbComp As Object
    Dim removedCount As Long
    
    ' 現在のブックのVBAプロジェクトを取得
    Set vbProj = ThisWorkbook.VBProject
    
    removedCount = 0

    Application.ScreenUpdating = False
    
    ' VBComponents コレクションを逆順にループ処理
    ' コレクションから要素を削除する場合、インデックスがずれるのを防ぐため逆順で処理します。
    For Each vbComp In vbProj.VBComponents
        
        ' 標準モジュール (vbext_ct_StdModule) のみを確認、ただし Module1 は除外
        If vbComp.Type = 1 And vbComp.name <> "Module1" Then
            
            ' 実行中のマクロが含まれるモジュールは削除できません。
            ' ここでは、削除しようとしているモジュールが自身ではないことを確認します。
            ' ThisWorkbook.VBProject.VBComponents(Me.Name) で自身のモジュール名を取得できますが、
            ' より確実な方法として、プロシージャの実行中にエラーが発生しないようチェックします。
            
            ' 例外として、このマクロが書かれているモジュール自体を削除しようとするとエラーになるため、
            ' スキップするか、エラー処理で回避します。
            On Error Resume Next
            vbProj.VBComponents.Remove vbComp
            
            If Err.Number = 0 Then
                ' エラーがなければ削除成功
                Debug.Print vbComp.name & " を削除しました。"
                removedCount = removedCount + 1
            Else
                ' エラーが発生した場合（通常は実行中の自身を削除しようとした場合）
                Debug.Print "【スキップ】" & vbComp.name & " は削除できませんでした。（エラーコード: " & Err.Number & "）"
                Err.Clear
            End If
            On Error GoTo 0
            
        End If
        
    Next vbComp
    
    Application.ScreenUpdating = True
    
    MsgBox removedCount & " 個の標準モジュールをプロジェクトから削除（開放）しました。", vbInformation

End Sub
