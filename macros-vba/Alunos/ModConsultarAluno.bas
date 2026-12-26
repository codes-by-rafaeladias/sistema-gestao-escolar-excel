Attribute VB_Name = "ModConsultarAluno"
Sub ConsultarAluno()

Dim WsAlunos As Worksheet
Dim WsDadosAlunos As Worksheet
Dim tabela As ListObject
Dim celula As Range


Set WsAlunos = ThisWorkbook.Worksheets("ALUNOS")
Set WsDadosAlunos = ThisWorkbook.Worksheets("DADOS_ALUNOS")
Set tabela = WsDadosAlunos.ListObjects("ALUNOS")

'Capturar nome ou ID
idAluno = WsAlunos.Range("F12").Value
nome = WsAlunos.Range("F13").Value
If idAluno = "" _
And nome = "" Then

MsgBox "Informe ID ou nome para consultar um aluno", vbExclamation
Exit Sub

End If

If idAluno <> "" Then
For Each celula In _
WsDadosAlunos.Range("A1:A300")
        
        If celula.Value = idAluno Then
        
        linha = celula.Row
        nome = WsDadosAlunos.Cells(linha, 2).Value
        data_nascimento = WsDadosAlunos.Cells(linha, 3).Value
        sexo = WsDadosAlunos.Cells(linha, 4).Value
        cidade = WsDadosAlunos.Cells(linha, 5).Value
        idTurma = WsDadosAlunos.Cells(linha, 7).Value
        Status = WsDadosAlunos.Cells(linha, 8).Value
        
        End If
        
    Next celula
    
Else
For Each celula In _
WsDadosAlunos.Range("B1:B300")
        
        If celula.Value = nome Then
        
        linha = celula.Row
        idAluno = WsDadosAlunos.Cells(linha, 1).Value
        data_nascimento = WsDadosAlunos.Cells(linha, 3).Value
        sexo = WsDadosAlunos.Cells(linha, 4).Value
        cidade = WsDadosAlunos.Cells(linha, 5).Value
        idTurma = WsDadosAlunos.Cells(linha, 7).Value
        Status = WsDadosAlunos.Cells(linha, 8).Value
        
        End If
        
    Next celula

End If

If idAluno <> "" _
And nome <> "" _
And data_nascimento <> "" _
And sexo <> "" _
And cidade <> "" _
And idTurma <> "" _
And Status <> "" Then

MsgBox "Dados do Aluno: " & idAluno & " Nome: " & nome & " Data de nascimento: " & data_nascimento & " Sexo: " & sexo & " Cidade: " & cidade & " Turma: " & idTurma & " Status: " & Status, vbInformation

Else

MsgBox "Não foi encontrado aluno correspondente ao(s) dado(s) informado(s)", vbExclamation

End If

End Sub
