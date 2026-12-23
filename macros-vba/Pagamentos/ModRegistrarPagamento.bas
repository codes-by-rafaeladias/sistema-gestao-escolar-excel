Attribute VB_Name = "ModRegistrarPagamento"
Sub RegistrarPagamento()

Dim WsPagamentos As Worksheet
Dim WsMensalidades As Worksheet
Dim tabelaPagamentos As ListObject
Dim tabelaMensalidades As ListObject
Dim novaLinha As ListRow
Dim idPagamento As String

Set WsPagamentos = ThisWorkbook.Worksheets("PAGAMENTOS")
Set WsMensalidades = ThisWorkbook.Worksheets("MENSALIDADES")
Set tabelaMensalidades = WsMensalidades.ListObjects("MENSALIDADES")
Set tabelaPagamentos = WsPagamentos.ListObjects("PAGAMENTOS")

idPagamento = Trim(CStr(WsPagamentos.Range("I3").Value))

' Validar o ID
    If idPagamento = "" Then
        MsgBox "Informe o ID do pagamento.", vbExclamation
        Exit Sub
    End If
    
' Verificar duplicidade
    Set encontrado = tabelaPagamentos.ListColumns("ID_Pagamento") _
        .DataBodyRange.Find( _
        What:=idPagamento, _
        LookIn:=xlValues, _
        LookAt:=xlWhole)

    If Not encontrado Is Nothing Then
        MsgBox "Este ID já existe no banco de dados.", vbCritical
        Exit Sub
    End If

'Verificar dados obrigatórios

If WsPagamentos.Range("I4").Value = "" _
        Or WsPagamentos.Range("I5").Value = "" _
        Or WsPagamentos.Range("I6").Value = "" _
        Or WsPagamentos.Range("I7").Value = "" Then

        MsgBox "Preencha todos os campos obrigatórios.", vbExclamation
        Exit Sub

End If

'Verificar se ID da Mensalidade existe

idMensalidade = Trim(CStr(WsPagamentos.Range("I4").Value))

Set mensalidadeEncontrada = tabelaMensalidades.ListColumns("ID_Mensalidade") _
        .DataBodyRange.Find( _
        What:=idMensalidade, _
        LookIn:=xlValues, _
        LookAt:=xlWhole)

    If mensalidadeEncontrada Is Nothing Then
        MsgBox "Este ID de Mensalidade não existe no banco de dados.", vbCritical
        Exit Sub
    End If

'Transferir dados do formulário

Set novaLinha = tabelaPagamentos.ListRows.Add

With novaLinha.Range

        .Cells(1, 1).Value = idPagamento
        .Cells(1, 2).Value = WsPagamentos.Range("I4").Value
        .Cells(1, 3).Value = WsPagamentos.Range("I5").Value
        .Cells(1, 4).Value = WsPagamentos.Range("I6").Value
        .Cells(1, 5).Value = WsPagamentos.Range("I7").Value

    End With

    MsgBox "Pagamento registrado com sucesso!", vbInformation

End Sub
