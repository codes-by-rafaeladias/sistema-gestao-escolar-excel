Attribute VB_Name = "ModCadastrarTurma"
Sub CadastrarTurma()

Dim Ws As Worksheet
Dim tabela As ListObject
Dim novaLinha As ListRow
Dim idTurma As String
Dim encontrado As Range

Set Ws = ThisWorkbook.Worksheets("TURMAS")
Set tabela = Ws.ListObjects("TURMAS")

' Capturar o ID informado
idTurma = Trim(CStr(Ws.Range("O3").Value))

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
    If Ws.Range("O4").Value = "" _
        Or Ws.Range("O5").Value = "" _
        Or Ws.Range("O6").Value = "" _
        Or Ws.Range("O7").Value = "" _
        Or Ws.Range("O8").Value = "" _
        Or Ws.Range("O9").Value = "" Then

        MsgBox "Preencha todos os campos obrigatórios.", vbExclamation
        Exit Sub

    End If
    
    Set novaLinha = tabela.ListRows.Add
    
    ' Transferir os dados do formulário
    With novaLinha.Range

        .Cells(1, 1).Value = idTurma
        .Cells(1, 2).Value = Ws.Range("O4").Value
        .Cells(1, 3).Value = Ws.Range("O5").Value
        .Cells(1, 4).Value = Ws.Range("O6").Value
        .Cells(1, 5).Value = Ws.Range("O7").Value
        .Cells(1, 6).Value = Ws.Range("O8").Value
        .Cells(1, 7).Value = Ws.Range("O9").Value

    End With

    MsgBox "Turma registrada com sucesso!", vbInformation

End Sub
