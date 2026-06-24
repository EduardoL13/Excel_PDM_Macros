Sub Main()

    Dim parametersWS As Worksheet
    Dim propsWS As Worksheet
    Dim propsCol As Integer
    Dim propsKeyStringCol As Integer
    Dim propsKeyStringEntry As Integer
    Dim lastPropsEntry As Integer
    Dim rangeCellsKeyStrings As Range
    Dim startCell As Range
    Dim endCell As Range
    Dim i As Integer
    
    Set parametersWS = ActiveWorkbook.Sheets("pParams") '
    Set propsWS = ActiveWorkbook.Sheets("props")
    
    propsCol = 3 'E SF Product Profile data target column
    propsKeyStringCol = 2 'B
    propsKeyStringEntry = 2 'Start value for each occurrence in the props WS
    lastEntry = propsWS.Cells(propsWS.Rows.Count, propsKeyStringCol).End(xlUp).Row 'Last entry of the occurrences
    
    Set startCell = propsWS.Cells(propsKeyStringEntry, propsKeyStringCol)
    Set endCell = propsWS.Cells(lastEntry, propsKeyStringCol)
    
    Set rangeCellsKeyStrings = propsWS.Range(startCell, endCell)
    
    For i = 2 To rangeCellsKeyStrings.Count + 1
    
        DescFiller parametersWS, propsWS, propsCol, propsKeyStringCol, i

    Next i
    

End Sub
