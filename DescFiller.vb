Sub DescFiller(paramWS As Worksheet, targetWS As Worksheet, targetCol As Integer, keyStringCol As Integer, keyStringEntry As Integer)

    Dim startCell As Range, endCell As Range, startValueCell As Range, endValueCell As Range
    Dim rngABuscar As Range, rngAValueBuscar As Range
    Dim listVals As New Collection
    Dim resultString As String
    Dim i As Long
    Dim startEntry As Integer
    Dim lastEntry As Integer
    
    startEntry = 2
    lastEntry = paramWS.Cells(paramWS.Rows.Count, 1).End(xlUp).Row
    
    ' Definición de rangos
    
    Set startCell = paramWS.Cells(startEntry, 1) ' A2
    Set endCell = paramWS.Cells(lastEntry, 1)   ' A7
    
    Set startValueCell = paramWS.Cells(startEntry, 2) ' B2
    Set endValueCell = paramWS.Cells(lastEntry, 2)   ' B7
    
    Set rngABuscar = paramWS.Range(startCell, endCell)
    Set rngAValueBuscar = paramWS.Range(startValueCell, endValueCell)
    
    ' look for names containing key strings and save their values if true
    For i = 1 To rngABuscar.Count
        If InStr(1, rngABuscar.Cells(i).Value, targetWS.Cells(keyStringEntry, keyStringCol)) > 0 Then
            listVals.Add rngAValueBuscar.Cells(i).Value
            
        ElseIf InStr(1, rngABuscar.Cells(i).Value, Left(targetWS.Cells(keyStringEntry, keyStringCol), Len(targetWS.Cells(keyStringEntry, keyStringCol)) - 1)) > 0 Then
            listVals.Add rngAValueBuscar.Cells(i).Value
            
        ElseIf InStr(1, rngABuscar.Cells(i).Value, Left(targetWS.Cells(keyStringEntry, keyStringCol), Len(targetWS.Cells(keyStringEntry, keyStringCol)) - 2)) > 0 Then
            listVals.Add rngAValueBuscar.Cells(i).Value
            
        End If
        
    Next i
    
    ' Creates string with saved values in listVals
    For i = 1 To listVals.Count
        resultString = resultString & listVals(i)
        If i < listVals.Count Then
            resultString = resultString & "X" '"""x"
        End If
    Next i
    ' Prints in cell output string
    If listVals.Count = 1 Then
        targetWS.Cells(keyStringEntry, targetCol).Value = resultString & """ THK"
    Else
        targetWS.Cells(keyStringEntry, targetCol).Value = resultString
    End If
End Sub
