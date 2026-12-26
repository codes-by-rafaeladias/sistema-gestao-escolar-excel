Attribute VB_Name = "ModLimparCadastroAlunos"
Sub LimparCadastroAlunos()

Dim Ws As Worksheet

Set Ws = ThisWorkbook.Worksheets("ALUNOS")

' Limpar campos de preenchimento
Ws.Range("I13:J13").ClearContents
Ws.Range("I14:J14").ClearContents
Ws.Range("I15:J15").ClearContents
Ws.Range("I16:J16").ClearContents
Ws.Range("I18:J18").ClearContents
Ws.Range("I19:J19").ClearContents

End Sub
