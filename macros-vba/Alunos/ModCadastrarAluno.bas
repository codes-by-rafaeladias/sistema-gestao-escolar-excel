Attribute VB_Name = "ModCadastrarAluno"
Sub CadastrarAluno()

Dim WsAlunos As Worksheet
Dim WsTurmas As Worksheet
Dim tabela As ListObject
Dim novaLinha As ListRow
Dim idAluno As String
Dim encontrado As Range
Dim celula As Range
Dim linha As Long
Dim capacidade As Long
Dim ocupacao As Long

Set WsAlunos = ThisWorkbook.Worksheets("ALUNOS")
Set WsTurmas = ThisWorkbook.Worksheets("TURMAS")
Set tabela = WsAlunos.ListObjects("ALUNOS")

' Capturar o ID informado
idAluno = Trim(CStr(WsAlunos.Range("Q3").Value))

' Validar o ID
    If idAluno = "" Then
        MsgBox "Informe o ID do aluno.", vbExclamation
        Exit Sub
    End If
    
' Verificar duplicidade
    Set encontrado = tabela.ListColumns("ID_Aluno") _
        .DataBodyRange.Find( _
        What:=idAluno, _
        LookIn:=xlValues, _
        LookAt:=xlWhole)

    If Not encontrado Is Nothing Then
        MsgBox "Este ID já existe no banco de dados.", vbCritical
        Exit Sub
    End If

 ' Validar campos obrigatórios
    If WsAlunos.Range("Q4").Value = "" _
        Or WsAlunos.Range("Q5").Value = "" _
        Or WsAlunos.Range("Q6").Value = "" _
        Or WsAlunos.Range("Q7").Value = "" _
        Or WsAlunos.Range("Q8").Value = "" _
        Or WsAlunos.Range("Q9").Value = "" _
        Or WsAlunos.Range("Q10").Value = "" Then

        MsgBox "Preencha todos os campos obrigatórios.", vbExclamation
        Exit Sub

    End If
    
    'Validar turma - verificar ocupação
    For Each celula In _
        WsTurmas.Range("A1:A100")
        
        If celula.Value = WsAlunos.Range("Q9").Value Then
        
        linha = celula.Row
        capacidade = WsTurmas.Cells(linha, 6).Value
        ocupacao = WsTurmas.Cells(linha, 8).Value
        
        If ocupacao = capacidade Then
        
        MsgBox "A turma informada já atingiu sua capacidade máxima", vbInformation
        
        Exit Sub
        
        End If
        
        End If
        
    Next celula
    
    Set novaLinha = tabela.ListRows.Add
    
    ' Transferir os dados do formulário
    With novaLinha.Range

        .Cells(1, 1).Value = idAluno
        .Cells(1, 2).Value = WsAlunos.Range("Q4").Value
        .Cells(1, 3).Value = WsAlunos.Range("Q5").Value
        .Cells(1, 4).Value = WsAlunos.Range("Q6").Value
        .Cells(1, 5).Value = WsAlunos.Range("Q7").Value
        .Cells(1, 6).Value = WsAlunos.Range("Q8").Value
        .Cells(1, 7).Value = WsAlunos.Range("Q9").Value
        .Cells(1, 8).Value = WsAlunos.Range("Q10").Value

    End With

    MsgBox "Aluno registrado com sucesso!", vbInformation

End Sub

