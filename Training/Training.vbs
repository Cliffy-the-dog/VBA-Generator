' Script to go through all input rows, do the computation
' and copy the result to the corresponding row in the output
' sheet.
Sub Training()
    Dim InputStartRow As Integer
    Dim OutputStartRow As Integer
    Dim InputSheetName As String
    Dim CalculationsSheetName As String
    Dim OutputSheetName As String

    InputStartRow = 2
    OutputStartRow = 2
    InputSheetName = "Inputs"
    CalculationsSheetName = "Calculations"
    OutputSheetName = "Output"
 


    Do While Not IsEmpty(Worksheets(InputSheetName).Range("A" & InputStartRow).Value)

        Worksheets(CalculationsSheetName).Range("A2").Value = Worksheets(InputSheetName).Range("A" & InputStartRow).Value

        Worksheets(OutputSheetName).Range("A" & OutputStartRow) = Worksheets(CalculationsSheetName).Range("E2")

        InputStartRow = InputStartRow + 1
        OutputStartRow = OutputStartRow + 1

    Loop

End Sub
