Attribute VB_Name = "ModLimparRegistroPagamento"
Sub LimparRegistroPagamento()

Dim Ws As Worksheet

Set Ws = ThisWorkbook.Worksheets("PAGAMENTOS")

' Limpar campos de preenchimento
Ws.Range("H13:I13").ClearContents
Ws.Range("H14:I14").ClearContents
Ws.Range("H15:I15").ClearContents
Ws.Range("H16:I16").ClearContents

End Sub
