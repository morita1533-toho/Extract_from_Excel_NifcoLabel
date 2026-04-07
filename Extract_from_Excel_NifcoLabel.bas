Option Explicit

Sub 複数Excel読込_指定セル抽出_コンソール出力()

    Dim files As Variant
    Dim selectedItem As Variant
    
    Dim wb As Workbook
    Dim ws As Worksheet
    
    Dim results() As Variant
    Dim rowCount As Long
    Dim colCount As Long
    Dim i As Long
    
    Dim filePath As String
    Dim fileName As String
    
    colCount = 10
    rowCount = 0

    files = Application.GetOpenFilename( _
        FileFilter:="Excelファイル (*.xlsx; *.xlsm; *.xls), *.xlsx; *.xlsm; *.xls", _
        Title:="読み込むExcelファイルを選択してください", _
        MultiSelect:=True)
    
    If VarType(files) = vbBoolean Then
        Debug.Print "キャンセルされました。"
        Exit Sub
    End If
    
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    
    On Error GoTo ErrHandler
    
    For Each selectedItem In files
        
        filePath = CStr(selectedItem)
        fileName = Dir(filePath)
        
        Debug.Print "開く: " & filePath
        
        Set wb = Workbooks.Open(Filename:=filePath, ReadOnly:=True)
        
        For Each ws In wb.Worksheets
            
            Debug.Print "  シート確認: " & ws.Name
            
            If InStr(ws.Name, "紙") = 0 Then
                
                rowCount = rowCount + 1
                
                If rowCount = 1 Then
                    ReDim results(1 To colCount, 1 To 1)
                Else
                    ReDim Preserve results(1 To colCount, 1 To rowCount)
                End If
                
                results(1, rowCount) = fileName
                results(2, rowCount) = ws.Name
                results(3, rowCount) = ws.Range("B6").Value
                results(4, rowCount) = ws.Range("E19").Value
                results(5, rowCount) = ws.Range("E25").Value
                results(6, rowCount) = ws.Range("E30").Value
                results(7, rowCount) = ws.Range("B34").Value
                results(8, rowCount) = ws.Range("I40").Value
                results(9, rowCount) = ws.Range("M40").Value
                results(10, rowCount) = filePath
                
                Debug.Print "    取得OK: " & ws.Name
            Else
                Debug.Print "    スキップ: " & ws.Name
            End If
            
        Next ws
        
        wb.Close SaveChanges:=False
        Set wb = Nothing
        
    Next selectedItem
    
    Debug.Print String(100, "-")
    Debug.Print "No", vbTab, "ファイル名", vbTab, "シート名", vbTab, "B6", vbTab, "E19", vbTab, "E25", vbTab, "E30", vbTab, "B34", vbTab, "I40", vbTab, "M40"
    Debug.Print String(100, "-")
    
    If rowCount = 0 Then
        Debug.Print "対象データなし"
    Else
        For i = 1 To rowCount
            Debug.Print i, _
                        results(1, i), _
                        results(2, i), _
                        results(3, i), _
                        results(4, i), _
                        results(5, i), _
                        results(6, i), _
                        results(7, i), _
                        results(8, i), _
                        results(9, i)
        Next i
    End If
    
    Debug.Print "処理完了: " & rowCount & " 件"

SafeExit:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Exit Sub

ErrHandler:
    Debug.Print "エラー番号: " & Err.Number
    Debug.Print "エラー内容: " & Err.Description
    Debug.Print "対象ファイル: " & filePath
    If Not ws Is Nothing Then Debug.Print "対象シート: " & ws.Name
    
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    On Error GoTo 0
    
    Resume SafeExit

End Sub