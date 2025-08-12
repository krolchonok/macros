# macros

## split excel 
```
Sub SplitCellByInput()
    Dim userInput As String
    Dim numRows As Integer
    Dim sel As Selection

    Set sel = Selection

    ' Проверь, находится ли курсор внутри таблицы
    If Not sel.Information(wdWithInTable) Then
        MsgBox "Помести курсор в ячейку таблицы!", vbExclamation
        Exit Sub
    End If

    ' Запросить ввод числа
    userInput = InputBox("Введи количество нужных строк в ячейке:", "Разделить ячейку")
    If userInput = "" Or Not IsNumeric(userInput) Then Exit Sub
    numRows = Val(userInput)
    If numRows < 2 Then
        MsgBox "Число строк должно быть больше 1!", vbExclamation
        Exit Sub
    End If

    ' Разбить ячейку на numRows строк, 1 столбец
    sel.Cells(1).Split numRows, 1
End Sub
```
CVE color
```
Sub HighlightRiskCells()
    Dim cell As Cell
    Dim cellText As String

    ' Проверяем, выделены ли ячейки таблицы
    If Selection.Information(wdWithInTable) = False Then
        MsgBox "Пожалуйста, выделите ячейки таблицы перед запуском макроса.", vbExclamation
        Exit Sub
    End If
    
    ' Перебираем выделенные ячейки
    For Each cell In Selection.Cells
        cellText = Trim(cell.Range.Text)
        
        ' Убираем последние два символа конца ячейки (Chr(13) и Chr(7))
        cellText = Left(cellText, Len(cellText) - 2)
        
        If InStr(1, cellText, "Критический", vbTextCompare) > 0 Then
            cell.Shading.BackgroundPatternColor = RGB(255, 153, 153) ' #FF9999
        ElseIf InStr(1, cellText, "Высокий", vbTextCompare) > 0 Then
            cell.Shading.BackgroundPatternColor = RGB(255, 204, 204) ' #FFCCCC
        ElseIf InStr(1, cellText, "Средний", vbTextCompare) > 0 Then
            cell.Shading.BackgroundPatternColor = RGB(255, 242, 204) ' #FFF2CC
        End If
    Next cell
End Sub
```
Cve color string
```
Sub HighlightSelectionByLastCell()
    Dim tbl As Table
    Dim rowStart As Long, colStart As Long
    Dim rowEnd As Long, colEnd As Long
    Dim r As Long, c As Long
    Dim lastCellText As String
    Dim colorValue As Long

    ' Проверка, что выделение в таблице
    If Selection.Information(wdWithInTable) = False Then
        MsgBox "Пожалуйста, выделите диапазон ячеек таблицы.", vbExclamation
        Exit Sub
    End If

    Set tbl = Selection.Tables(1)

    ' Границы выделения
    rowStart = Selection.Cells(1).RowIndex
    colStart = Selection.Cells(1).ColumnIndex
    rowEnd = Selection.Cells(Selection.Cells.Count).RowIndex
    colEnd = Selection.Cells(Selection.Cells.Count).ColumnIndex

    ' Перебор строк внутри выделения
    For r = rowStart To rowEnd
        ' Берём текст последней выделенной ячейки в строке
        lastCellText = tbl.cell(r, colEnd).Range.Text
        lastCellText = Replace(lastCellText, Chr(13), "") ' убираем символ конца абзаца
        lastCellText = Replace(lastCellText, Chr(7), "")  ' убираем маркер конца ячейки
        lastCellText = Trim(lastCellText)                 ' убираем пробелы

        ' Определяем цвет
        colorValue = -1
        If InStr(1, lastCellText, "Критический", vbTextCompare) > 0 Then
            colorValue = RGB(255, 153, 153) ' #FF9999
        ElseIf InStr(1, lastCellText, "Высокий", vbTextCompare) > 0 Then
            colorValue = RGB(255, 204, 204) ' #FFCCCC
        ElseIf InStr(1, lastCellText, "Средний", vbTextCompare) > 0 Then
            colorValue = RGB(255, 242, 204) ' #FFF2CC
        End If

        ' Красим только выделенные по ширине ячейки
        If colorValue <> -1 Then
            For c = colStart To colEnd
                tbl.cell(r, c).Shading.BackgroundPatternColor = colorValue
            Next c
        End If
    Next r
End Sub
```
Remove \n word sheet
```
Sub RemoveLineBreaksInSelectedCells()
    Dim cell As Cell
    Dim cellText As String
    
    ' Проверка, что выделение в таблице
    If Selection.Information(wdWithInTable) = False Then
        MsgBox "Пожалуйста, выделите ячейки в таблице.", vbExclamation
        Exit Sub
    End If
    
    ' Перебираем все выделенные ячейки
    For Each cell In Selection.Cells
        cellText = cell.Range.Text
        
        ' Убираем маркер конца ячейки, чтобы не повредить таблицу
        cellText = Left(cellText, Len(cellText) - 2)
        
        ' Заменяем жёсткие переносы абзаца и мягкие переносы строк пробелами
        cellText = Replace(cellText, Chr(13), " ")
        cellText = Replace(cellText, Chr(11), " ")
        
        ' Записываем обратно текст в ячейку
        cell.Range.Text = cellText
    Next cell
End Sub
```
