Attribute VB_Name = "ModRegistrarMensalidade"
Sub RegistrarMensalidade()

Dim WsAlunos As Worksheet
Dim WsMensalidades As Worksheet
Dim WsDadosMensalidades As Worksheet
Dim tabela As ListObject
Dim tabelaAlunos As ListObject
Dim novaLinha As ListRow
Dim idMensalidade As String

Set WsAlunos = ThisWorkbook.Worksheets("DADOS_ALUNOS")
Set WsMensalidades = ThisWorkbook.Worksheets("MENSALIDADES")
Set WsDadosMensalidades = ThisWorkbook.Worksheets("DADOS_MENSALIDADES")
Set tabela = WsDadosMensalidades.ListObjects("MENSALIDADES")
Set tabelaAlunos = WsAlunos.ListObjects("ALUNOS")

idMensalidade = Trim(CStr(WsMensalidades.Range("H12").Value))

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

If WsMensalidades.Range("H13").Value = "" _
        Or WsMensalidades.Range("H14").Value = "" _
        Or WsMensalidades.Range("H15").Value = "" _
        Or WsMensalidades.Range("H16").Value = "" Then

        MsgBox "Preencha todos os campos obrigatórios.", vbExclamation
        Exit Sub

End If

'Verificar se ID do Aluno existe

idAluno = Trim(CStr(WsMensalidades.Range("H13").Value))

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
        .Cells(1, 2).Value = WsMensalidades.Range("H13").Value
        .Cells(1, 3).Value = WsMensalidades.Range("H14").Value
        .Cells(1, 4).Value = WsMensalidades.Range("H15").Value
        .Cells(1, 5).Value = WsMensalidades.Range("H16").Value

    End With

    MsgBox "Mensalidade registrada com sucesso!", vbInformation


End Sub
