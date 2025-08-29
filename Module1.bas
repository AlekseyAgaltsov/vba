Attribute VB_Name = "Module1"
Sub JournaLNK()
    Dim objWord As Object
    Dim FileSource As String
    Dim FileOutput As String
    Dim objDoc As Object
    
    'Показываем форму для ввода номера строки
    UserForm1.Show
    Dim valueFromForm As String
    rowNumber = UserForm1.TextBox1.Text
          
    'Инициализация
    Set objWord = CreateObject("Word.Application")
    objWord.Visible = True
    
    If Cells(rowNumber, 11) = "ВИК" Then
        FileSource = ThisWorkbook.Path & "\Шаблон.docx"
    Else
        FileSource = ThisWorkbook.Path & "\Шаблон2.docx"
    End If
        
    'Пути к файлам
    outputFileName = Cells(rowNumber, 1).Value
    
    If Cells(rowNumber, 11) = "ВИК" Then
        FileOutput = ThisWorkbook.Path & "\" & "Заключение ВИК №" & outputFileName & ".docx"
    Else
        FileOutput = ThisWorkbook.Path & "\" & "Заключение ПВК №" & outputFileName & ".docx"
    End If
    
    Set wsSheet1 = ThisWorkbook.Worksheets("Лист1")
    Set wsSheet2 = ThisWorkbook.Worksheets("Лист2")
    
    'Открываем документ
    Set objDoc = objWord.Documents.Open(FileSource)
    
    'Вставляем данные в закладки
    With objDoc
        .Bookmarks("НомерЗаключения").Range.Text = wsSheet1.Cells(rowNumber, 1).Value
        .Bookmarks("ДатаЗаключения").Range.Text = wsSheet1.Cells(rowNumber, 2).Value
        .Bookmarks("ОбъектКонтроля").Range.Text = wsSheet1.Cells(rowNumber, 4).Value
        .Bookmarks("Заказчик").Range.Text = wsSheet1.Cells(rowNumber, 7).Value
        .Bookmarks("НОК").Range.Text = wsSheet1.Cells(rowNumber, 5).Value
        .Bookmarks("ОК").Range.Text = wsSheet1.Cells(rowNumber, 4).Value
        .Bookmarks("Прим").Range.Text = wsSheet1.Cells(rowNumber, 9).Value
        .Bookmarks("Дата1").Range.Text = wsSheet1.Cells(rowNumber, 2).Value
        .Bookmarks("Дата2").Range.Text = wsSheet1.Cells(rowNumber, 2).Value
        .Bookmarks("Дата3").Range.Text = wsSheet1.Cells(rowNumber, 2).Value
        .Bookmarks("ФИО").Range.Text = wsSheet1.Cells(rowNumber, 3).Value
        .Bookmarks("ФИО2").Range.Text = wsSheet1.Cells(rowNumber, 3).Value
    End With
    
    If Cells(rowNumber, 11) = "ВИК" Then
        With objDoc
            .Bookmarks("СИ").Range.Text = wsSheet2.Cells(8, 12).Value
        End With
    Else
        With objDoc
            .Bookmarks("СИ").Range.Text = wsSheet2.Cells(17, 12).Value
        End With
    End If
    
    If Cells(rowNumber, 3) = "Улокин В.Ю." Then
        With objDoc
            .Bookmarks("Licence1").Range.Text = wsSheet2.Cells(25, 4).Value
            .Bookmarks("Licence2").Range.Text = wsSheet2.Cells(25, 4).Value
        End With
    ElseIf Cells(rowNumber, 3) = "Агальцов А.А." Then
        With objDoc
            .Bookmarks("Licence1").Range.Text = wsSheet2.Cells(24, 4).Value
            .Bookmarks("Licence2").Range.Text = wsSheet2.Cells(24, 4).Value
        End With
    ElseIf Cells(rowNumber, 3) = "Гусаров А.Л." Then
        With objDoc
            .Bookmarks("Licence1").Range.Text = wsSheet2.Cells(26, 4).Value
            .Bookmarks("Licence2").Range.Text = wsSheet2.Cells(26, 4).Value
        End With
    ElseIf Cells(rowNumber, 3) = "Погонин Д.В." Then
        With objDoc
            .Bookmarks("Licence1").Range.Text = wsSheet2.Cells(23, 4).Value
            .Bookmarks("Licence2").Range.Text = wsSheet2.Cells(23, 4).Value
        End With
    ElseIf Cells(rowNumber, 3) = "Храпко С.И." Then
        With objDoc
            .Bookmarks("Licence1").Range.Text = wsSheet2.Cells(22, 4).Value
            .Bookmarks("Licence2").Range.Text = wsSheet2.Cells(22, 4).Value
        End With
    ElseIf Cells(rowNumber, 3) = "Тюрин А.А." Then
        With objDoc
            .Bookmarks("Licence1").Range.Text = wsSheet2.Cells(21, 4).Value
            .Bookmarks("Licence2").Range.Text = wsSheet2.Cells(21, 4).Value
        End With
    End If
        
    'Сохраняем и закрываем
    objWord.ActiveDocument.SaveAs Filename:=FileOutput, FileFormat:=wdFormatDocument
    Set objWord = Nothing
End Sub

