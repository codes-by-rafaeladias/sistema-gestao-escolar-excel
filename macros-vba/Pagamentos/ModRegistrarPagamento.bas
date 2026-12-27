Attribute VB_Name = "ModRegistrarPagamento"
Sub RegistrarPagamento()

Dim WsPagamentos As Worksheet
Dim WsMensalidades As Worksheet
Dim WsDadosPagamentos As Worksheet
Dim tabelaPagamentos As ListObject
Dim tabelaMensalidades As ListObject
Dim novaLinha As ListRow
Dim idPagamento As String

Set WsPagamentos = ThisWorkbook.Worksheets("PAGAMENTOS")
Set WsDadosPagamentos = ThisWorkbook.Worksheets("DADOS_PAGAMENTOS")
Set WsMensalidades = ThisWorkbook.Worksheets("DADOS_MENSALIDADES")
Set tabelaMensalidades = WsMensalidades.ListObjects("MENSALIDADES")
Set tabelaPagamentos = WsDadosPagamentos.ListObjects("PAGAMENTOS")

idPagamento = Trim(CStr(WsPagamentos.Range("H12").Value))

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

If WsPagamentos.Range("H13").Value = "" _
        Or WsPagamentos.Range("H14").Value = "" _
        Or WsPagamentos.Range("H15").Value = "" _
        Or WsPagamentos.Range("H16").Value = "" Then

        MsgBox "Preencha todos os campos obrigatórios.", vbExclamation
        Exit Sub

End If

'Verificar se ID da Mensalidade existe

idMensalidade = Trim(CStr(WsPagamentos.Range("H13").Value))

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
        .Cells(1, 2).Value = WsPagamentos.Range("H13").Value
        .Cells(1, 3).Value = WsPagamentos.Range("H14").Value
        .Cells(1, 4).Value = WsPagamentos.Range("H15").Value
        .Cells(1, 5).Value = WsPagamentos.Range("H16").Value

    End With

    MsgBox "Pagamento registrado com sucesso!", vbInformation

End Sub
