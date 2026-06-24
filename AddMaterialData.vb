Sub AddMaterialDataForInventor()

    Dim propsWS As Worksheet ' Current properties worksheet
    Dim targetCol As Integer ' Column in which material data for Inventor will be printed
    Dim inputCol As Integer 'Column containing data that will be read (input)
    Dim startDataPos As Integer 'Row position where data starts
    Dim lastDataPos As Integer 'Row position where data ends
    Dim rangeInputCells As Range
    Dim startCell As Range
    Dim endCell As Range
    Dim i As Integer
    
    Set propsWS = ActiveWorkbook.Sheets("props") ' To be replaced by prompted entry
    
    targetCol = 11 ' MATERIAL INVENTOR PROPERTY COLUMN
    inputCol = 5 ' MATERIAL INPUT COLUMN
    startDataPos = 2 'Start value for each occurrence in the props WS
    lastDataPos = propsWS.Cells(propsWS.Rows.Count, inputCol).End(xlUp).Row 'Last entry of the occurrences
    
    ' Input cell
    Set startCell = propsWS.Cells(startDataPos, inputCol)
    Set endCell = propsWS.Cells(lastDataPos, inputCol)
    
    ' Output cell
    Set startOutputCell = propsWS.Cells(startDataPos, targetCol)
    Set endOutputCell = propsWS.Cells(lastDataPos, targetCol)
    
    
    Set rangeInputCells = propsWS.Range(startCell, endCell)
    
    For i = 1 To rangeInputCells.Count   ' Asumiendo que arranque desde 2
        
       If InStr(1, rangeInputCells.Cells(i).Value, "STEEL", inputCol) Then
           propsWS.Cells(i + 1, targetCol).Value = "Steel, alloy"
       ElseIf InStr(1, rangeInputCells.Cells(i).Value, "ALUMINUM", inputCol) Then
           propsWS.Cells(i + 1, targetCol).Value = "Aluminum 6061"
       ElseIf InStr(1, rangeInputCells.Cells(i).Value, "STAINLESS STEEL", inputCol) Then
           propsWS.Cells(i + 1, targetCol).Value = "Stainless steel"
       ElseIf InStr(1, rangeInputCells.Cells(i).Value, "ACRYLIC", inputCol) Then
           propsWS.Cells(i + 1, targetCol).Value = "Polycarbonate Clear"
       Else
           propsWS.Cells(i + 1, targetCol).Value = "Steel, alloy"
       End If
        
    Next i
    

End Sub
