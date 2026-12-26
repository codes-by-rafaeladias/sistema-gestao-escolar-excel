Attribute VB_Name = "ModAtualizarDadosExternos"
Sub AtualizarPlanilhas()

    With ThisWorkbook
        .Worksheets("DADOS_ALUNOS").ListObjects("ALUNOS").QueryTable.Refresh
        .Worksheets("DADOS_TURMAS").ListObjects("TURMAS").QueryTable.Refresh
        .Worksheets("DADOS_FREQUENCIA").ListObjects("FREQUENCIA").QueryTable.Refresh
        .Worksheets("DADOS_MENSALIDADES").ListObjects("MENSALIDADES").QueryTable.Refresh
        .Worksheets("DADOS_PAGAMENTOS").ListObjects("PAGAMENTOS").QueryTable.Refresh
    End With
    
    MsgBox "Dados atualizados!", vbInformation

End Sub
