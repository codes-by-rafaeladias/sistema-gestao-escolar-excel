Attribute VB_Name = "ModLimparCadastroTurma"
Sub LimparCadastroTurmas()

Dim Ws As Worksheet

Set Ws = ThisWorkbook.Worksheets("TURMAS")

' Limpar campos de preenchimento
Ws.Range("I13:J13").ClearContents
Ws.Range("I14:J14").ClearContents
Ws.Range("I15:J15").ClearContents
Ws.Range("I16:J16").ClearContents
Ws.Range("I17:J17").ClearContents
Ws.Range("I18:J18").ClearContents

End Sub
