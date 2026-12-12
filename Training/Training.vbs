Sub Test()

Dim InputCell As Integer
Dim OutputCell As Integer

InputCell = 2
OutputCell = 2


Do While Not IsEmpty(Worksheets(1).Range("A" & InputCell).Value)

    Worksheets(2).Range("A2").Value = Worksheets(1).Range("A" & InputCell).Value

    Worksheets(3).Range("A" & OutputCell) = Worksheets(2).Range("E2")

    InputCell = InputCell + 1
    OutputCell = OutputCell + 1

Loop

End Sub

