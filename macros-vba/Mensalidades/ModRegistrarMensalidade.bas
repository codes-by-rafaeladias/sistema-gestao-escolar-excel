Attribute VB_Name = "ModRegistrarMensalidade"
Sub RegistrarMensalidade()

Dim WsAlunos As Worksheet
Dim WsMensalidades As Worksheet
Dim tabela As ListObject
Dim tabelaAlunos As ListObject
Dim novaLinha As ListRow
Dim idMensalidade As String

Set WsAlunos = ThisWorkbook.Worksheets("ALUNOS")
Set WsMensalidades = ThisWorkbook.Worksheets("MENSALIDADES")
Set tabela = WsMensalidades.ListObjects("MENSALIDADES")
Set tabelaAlunos = WsAlunos.ListObjects("ALUNOS")

idMensalidade = Trim(CStr(WsMensalidades.Range("J3").Value))

' Validar o ID
    If idMensalidade = "" Then
        MsgBox "Informe o ID da mensalidade.", vbExclamation
        Exit Sub
    End If
    
' Verificar duplicidade
    Set encontrado = tabela.ListColumns("ID_Mensalidade") _
        .DataBodyRange.Find( _
        What:=idMensalidade, _
        LookIn:=xlValues, _
        LookAt:=xlWhole)

    If Not encontrado Is Nothing Then
        MsgBox "Este ID já existe no banco de dados.", vbCritical
        Exit Sub
    End If
    
'Verificar dados obrigatórios

If WsMensalidades.Range("J4").Value = "" _
        Or WsMensalidades.Range("J5").Value = "" _
        Or WsMensalidades.Range("J6").Value = "" _
        Or WsMensalidades.Range("J7").Value = "" Then

        MsgBox "Preencha todos os campos obrigatórios.", vbExclamation
        Exit Sub

End If

'Verificar se ID do Aluno existe

idAluno = Trim(CStr(WsMensalidades.Range("J4").Value))

Set alunoEncontrado = tabelaAlunos.ListColumns("ID_Aluno") _
        .DataBodyRange.Find( _
        What:=idAluno, _
        LookIn:=xlValues, _
        LookAt:=xlWhole)

    If alunoEncontrado Is Nothing Then
        MsgBox "Este ID de Aluno não existe no banco de dados.", vbCritical
        Exit Sub
    End If

'Transferir dados do formulário

Set novaLinha = tabela.ListRows.Add

With novaLinha.Range

        .Cells(1, 1).Value = idMensalidade
        .Cells(1, 2).Value = WsMensalidades.Range("J4").Value
        .Cells(1, 3).Value = WsMensalidades.Range("J5").Value
        .Cells(1, 4).Value = WsMensalidades.Range("J6").Value
        .Cells(1, 5).Value = WsMensalidades.Range("J7").Value

    End With

    MsgBox "Mensalidade registrada com sucesso!", vbInformation


End Sub
