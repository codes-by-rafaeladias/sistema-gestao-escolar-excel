Attribute VB_Name = "ModRegistrarFrequencia"
Sub RegistrarFrequencia()

Dim WsAlunos As Worksheet
Dim WsFrequencia As Worksheet
Dim tabela As ListObject
Dim tabelaAlunos As ListObject
Dim novaLinha As ListRow
Dim idFrequencia As String

Set WsAlunos = ThisWorkbook.Worksheets("ALUNOS")
Set WsFrequencia = ThisWorkbook.Worksheets("FREQUENCIA")
Set tabela = WsFrequencia.ListObjects("FREQUENCIA")
Set tabelaAlunos = WsAlunos.ListObjects("ALUNOS")

' Capturar o ID informado
idFrequencia = Trim(CStr(WsFrequencia.Range("H3").Value))

' Validar o ID
    If idFrequencia = "" Then
        MsgBox "Informe o ID da frequência.", vbExclamation
        Exit Sub
    End If
    
' Verificar duplicidade
    Set encontrado = tabela.ListColumns("ID_Registro") _
        .DataBodyRange.Find( _
        What:=idFrequencia, _
        LookIn:=xlValues, _
        LookAt:=xlWhole)

    If Not encontrado Is Nothing Then
        MsgBox "Este ID já existe no banco de dados.", vbCritical
        Exit Sub
    End If

'Verificar dados obrigatórios

If WsFrequencia.Range("H4").Value = "" _
        Or WsFrequencia.Range("H5").Value = "" _
        Or WsFrequencia.Range("H6").Value = "" Then

        MsgBox "Preencha todos os campos obrigatórios.", vbExclamation
        Exit Sub

End If

'Verificar se ID do Aluno existe

idAluno = Trim(CStr(WsFrequencia.Range("H4").Value))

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

        .Cells(1, 1).Value = idFrequencia
        .Cells(1, 2).Value = WsFrequencia.Range("H4").Value
        .Cells(1, 3).Value = WsFrequencia.Range("H5").Value
        .Cells(1, 4).Value = WsFrequencia.Range("H6").Value

    End With

    MsgBox "Frequência registrada com sucesso!", vbInformation

End Sub
