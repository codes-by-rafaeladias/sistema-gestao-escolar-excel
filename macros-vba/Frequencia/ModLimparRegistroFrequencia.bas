Attribute VB_Name = "ModLimparRegistroFrequencia"
Sub LimparRegistroFrequencia()

Dim Ws As Worksheet

Set Ws = ThisWorkbook.Worksheets("FREQUENCIA")

' Limpar campos de preenchimento
Ws.Range("H4:I4").ClearContents
Ws.Range("H5:I5").ClearContents
Ws.Range("H6:I6").ClearContents

End Sub
