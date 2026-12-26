Attribute VB_Name = "ModLimparConsultaAlunos"
Sub LimparConsultaAlunos()

Dim Ws As Worksheet

Set Ws = ThisWorkbook.Worksheets("ALUNOS")

' Limpar campos de preenchimento
Ws.Range("F12").ClearContents
Ws.Range("F13").ClearContents

End Sub
