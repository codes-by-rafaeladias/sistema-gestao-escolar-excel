Attribute VB_Name = "ModLimparConsultaTurmas"
Sub LimparConsultaTurmas()

Dim Ws As Worksheet

Set Ws = ThisWorkbook.Worksheets("TURMAS")

' Limpar campos de preenchimento
Ws.Range("F12").ClearContents

End Sub
