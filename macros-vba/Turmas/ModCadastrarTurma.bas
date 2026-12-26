Attribute VB_Name = "ModCadastrarTurma"
Sub CadastrarTurma()

Dim Ws As Worksheet
Dim WsTurmas As Worksheet
Dim tabela As ListObject
Dim novaLinha As ListRow
Dim idTurma As String
Dim encontrado As Range

Set Ws = ThisWorkbook.Worksheets("TURMAS")
Set WsTurmas = ThisWorkbook.Worksheets("DADOS_TURMAS")
Set tabela = WsTurmas.ListObjects("TURMAS")

' Capturar o ID informado
idTurma = Trim(CStr(Ws.Range("I12").Value))

' Validar o ID
    If idTurma = "" Then
        MsgBox "Informe o ID da turma.", vbExclamation
        Exit Sub
    End If
    
' Verificar duplicidade
    Set encontrado = tabela.ListColumns("ID_Turma") _
        .DataBodyRange.Find( _
        What:=idTurma, _
        LookIn:=xlValues, _
        LookAt:=xlWhole)

    If Not encontrado Is Nothing Then
        MsgBox "Este ID já existe no banco de dados.", vbCritical
        Exit Sub
    End If

 ' Validar campos obrigatórios
    If Ws.Range("I13").Value = "" _
        Or Ws.Range("I14").Value = "" _
        Or Ws.Range("I15").Value = "" _
        Or Ws.Range("I16").Value = "" _
        Or Ws.Range("I17").Value = "" _
        Or Ws.Range("I18").Value = "" Then

        MsgBox "Preencha todos os campos obrigatórios.", vbExclamation
        Exit Sub

    End If
    
    Set novaLinha = tabela.ListRows.Add
    
    ' Transferir os dados do formulário
    With novaLinha.Range

        .Cells(1, 1).Value = idTurma
        .Cells(1, 2).Value = Ws.Range("I13").Value
        .Cells(1, 3).Value = Ws.Range("I14").Value
        .Cells(1, 4).Value = Ws.Range("I15").Value
        .Cells(1, 5).Value = Ws.Range("I16").Value
        .Cells(1, 6).Value = Ws.Range("I17").Value
        .Cells(1, 7).Value = Ws.Range("I18").Value

    End With

    MsgBox "Turma registrada com sucesso!", vbInformation

End Sub
