Attribute VB_Name = "ModConsultarTurma"
Sub ConsultarTurma()

    Dim WsTurmas As Worksheet
    Dim WsDadosTurmas As Worksheet
    Dim tabela As ListObject
    Dim idTurma As String
    Dim celula As Range
    
    Set WsTurmas = ThisWorkbook.Worksheets("TURMAS")
    Set WsDadosTurmas = ThisWorkbook.Worksheets("DADOS_TURMAS")
    Set tabela = WsDadosTurmas.ListObjects("TURMAS")
    
    ' Capturar o ID informado
    idTurma = Trim(CStr(WsTurmas.Range("F12").Value))
    
    ' Validar o ID
    If idTurma = "" Then
        MsgBox "Informe o ID da turma.", vbExclamation
        Exit Sub
    End If
    
    'Procurar o ID na tabela
    For Each celula In _
        WsDadosTurmas.Range("A1:A100")
        
        If celula.Value = idTurma Then
        
        linha = celula.Row
        nomeTurma = WsDadosTurmas.Cells(linha, 2).Value
        serie = WsDadosTurmas.Cells(linha, 3).Value
        turno = WsDadosTurmas.Cells(linha, 4).Value
        professor = WsDadosTurmas.Cells(linha, 5).Value
        capacidade = WsDadosTurmas.Cells(linha, 6).Value
        mensalidade = WsDadosTurmas.Cells(linha, 7).Value
        
        End If
        
    Next celula
    
    If nomeTurma <> "" _
    And serie <> "" _
    And turno <> "" _
    And professor <> "" _
    And capacidade <> "" _
    And mensalidade <> "" Then
    
    MsgBox "Dados da Turma: " & idTurma & " Série: " & serie & " Turno: " & turno & " Professor: " & professor & " Capacidade: " & capacidade & " Mensalidade: " & mensalidade, vbInformation
    
    Else
    
    MsgBox "Não foi encontrada turma com o ID " & idTurma, vbExclamation
    
    End If
    
End Sub
