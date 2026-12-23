Attribute VB_Name = "ModLimparRegistroPagamento"
Sub LimparRegistroPagamento()

Dim Ws As Worksheet

Set Ws = ThisWorkbook.Worksheets("PAGAMENTOS")

' Limpar campos de preenchimento
Ws.Range("I4:J4").ClearContents
Ws.Range("I5:J5").ClearContents
Ws.Range("I6:J6").ClearContents
Ws.Range("I7:J7").ClearContents

End Sub
