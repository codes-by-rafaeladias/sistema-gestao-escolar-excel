Attribute VB_Name = "ModLimparConsultasPeriodo"
Sub LimparConsultasPeriodo()

Dim Ws As Worksheet

Set Ws = ThisWorkbook.Worksheets("CONSULTAS")

' Limpar campos de preenchimento
Ws.Range("L12:N12").ClearContents
Ws.Range("L14:N14").ClearContents
Ws.Range("L16:N16").ClearContents

End Sub

