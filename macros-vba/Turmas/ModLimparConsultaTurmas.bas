Attribute VB_Name = "ModLimparConsultaTurmas"
Sub LimparConsulta()

Dim Ws As Worksheet

Set Ws = ThisWorkbook.Worksheets("TURMAS")

' Limpar campos de preenchimento
Ws.Range("K3:L3").ClearContents

End Sub
