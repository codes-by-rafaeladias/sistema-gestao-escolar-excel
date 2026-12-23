Attribute VB_Name = "ModLimparCadastroAlunos"
Sub LimparCadastroAlunos()

Dim Ws As Worksheet

Set Ws = ThisWorkbook.Worksheets("ALUNOS")

' Limpar campos de preenchimento
Ws.Range("Q3:R3").ClearContents
Ws.Range("Q4:R4").ClearContents
Ws.Range("Q5:R5").ClearContents
Ws.Range("Q6:R6").ClearContents
Ws.Range("Q7:R7").ClearContents
Ws.Range("Q9:R9").ClearContents
Ws.Range("Q10:R10").ClearContents

End Sub
