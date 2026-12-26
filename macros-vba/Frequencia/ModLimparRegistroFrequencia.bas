Attribute VB_Name = "ModLimparRegistroFrequencia"
Sub LimparRegistroFrequencia()

Dim Ws As Worksheet

Set Ws = ThisWorkbook.Worksheets("FREQUENCIA")

' Limpar campos de preenchimento
Ws.Range("H13:I13").ClearContents
Ws.Range("H14:I14").ClearContents
Ws.Range("H15:I15").ClearContents

End Sub
