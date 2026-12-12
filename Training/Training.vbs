Sub Training()

    Dim InputStartRow As Integer
    Dim OutputCellRow As Integer

    InputStartRow = 2
    OutputCellRow = 2


    Do While Not IsEmpty(Worksheets("Input").Range("A" & InputStartRow).Value)

        Worksheets("Calculations").Range("A2").Value = Worksheets("Input").Range("A" & InputStartRow).Value

        Worksheets("Output").Range("A" & OutputCellRow) = Worksheets(2).Range("E2")

        InputStartRow = InputStartRow + 1
        OutputCellRow = OutputCellRow + 1

    Loop

End Sub

