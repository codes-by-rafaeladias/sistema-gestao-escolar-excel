Attribute VB_Name = "ModLimparRegistroMensalidade"
Sub LimparRegistroMensalidade():

Dim Ws As Worksheet

Set Ws = ThisWorkbook.Worksheets("MENSALIDADES")

' Limpar campos de preenchimento
Ws.Range("H13:I13").ClearContents
Ws.Range("H14:J14").ClearContents
Ws.Range("H15:J15").ClearContents


End Sub
