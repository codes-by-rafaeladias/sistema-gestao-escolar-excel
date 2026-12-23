Attribute VB_Name = "ModLimparRegistroMensalidade"
Sub LimparRegistroMensalidade():

Dim Ws As Worksheet

Set Ws = ThisWorkbook.Worksheets("MENSALIDADES")

' Limpar campos de preenchimento
Ws.Range("J4:K4").ClearContents
Ws.Range("J5:K5").ClearContents
Ws.Range("J6:K6").ClearContents


End Sub
