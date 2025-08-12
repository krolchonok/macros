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
