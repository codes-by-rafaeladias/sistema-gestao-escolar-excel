Attribute VB_Name = "ModLimparConsultaAlunos"
Sub LimparConsultaAlunos()

Dim Ws As Worksheet

Set Ws = ThisWorkbook.Worksheets("ALUNOS")

' Limpar campos de preenchimento
Ws.Range("L3:M3").ClearContents
Ws.Range("L4:M4").ClearContents

End Sub
