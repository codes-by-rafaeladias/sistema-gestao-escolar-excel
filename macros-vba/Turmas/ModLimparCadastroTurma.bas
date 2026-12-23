Attribute VB_Name = "ModLimparCadastroTurma"
Sub LimparFormulario()

Dim Ws As Worksheet

Set Ws = ThisWorkbook.Worksheets("TURMAS")

' Limpar campos de preenchimento
Ws.Range("O3:P3").ClearContents
Ws.Range("O4:P4").ClearContents
Ws.Range("O5:P5").ClearContents
Ws.Range("O6:P6").ClearContents
Ws.Range("O7:P7").ClearContents
Ws.Range("O8:P8").ClearContents
Ws.Range("O9:P9").ClearContents

End Sub
