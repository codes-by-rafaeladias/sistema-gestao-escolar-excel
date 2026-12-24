Attribute VB_Name = "ModConsultasPeriodo"
Sub ConsultasPeriodo()

Dim Consultas As Worksheet
Dim Destino As Worksheet
Dim ultimaLinha As Long
Dim ultimaColuna As Long
Dim linhaDestino As Long
Dim i As Long
Dim colunaData As Long
Dim Origem As Worksheet
Dim caminho As Variant

Set Consultas = ThisWorkbook.Worksheets("CONSULTAS")
Set Destino = ThisWorkbook.Worksheets("RELATORIO_CONSULTA")
colunaData = 3

'Capturar opção e datas
opcao = Consultas.Range("L16").Value
dataInicial = Consultas.Range("L12").Value
dataFinal = Consultas.Range("L14").Value
If opcao = "" _
And dataInicial = "" _
And dataFinal = "" Then

MsgBox "Informe os dados para realizar uma consulta", vbExclamation
Exit Sub

End If

'Associa planilha origem à opção assinalada
Select Case opcao

    Case "Pagamentos"
            Set Origem = ThisWorkbook.Worksheets("DADOS_PAGAMENTOS")

        Case "Frequências"
            Set Origem = ThisWorkbook.Worksheets("DADOS_FREQUENCIA")
        
        Case "Mensalidades"
            Set Origem = ThisWorkbook.Worksheets("DADOS_MENSALIDADES")

    End Select

'Verifica datas
If dataInicial > dataFinal Then
        MsgBox "A data inicial não pode ser maior que a final.", vbExclamation
        Exit Sub
End If

'Apagar origem da planilha
Destino.Cells.ClearContents

'Identificar limites da origem
    ultimaLinha = Origem.Cells(Origem.Rows.Count, colunaData).End(xlUp).Row

    ultimaColuna = Origem.Cells(1, Origem.Columns.Count).End(xlToLeft).Column

'Limpar resultados anteriores a partir da linha 1
    Destino.Range(Destino.Cells(1, 1), _
                  Destino.Cells(Destino.Rows.Count, ultimaColuna)).ClearContents

'Copiar cabeçalhos da origem para a linha 22
    Destino.Cells(1, 1).Resize(1, ultimaColuna).Value = _
    Origem.Cells(1, 1).Resize(1, ultimaColuna).Value

'Primeira linha disponível para os registros
    linhaDestino = 2

'Percorrer os registros da origem
    For i = 2 To ultimaLinha

        If IsDate(Origem.Cells(i, colunaData).Value) Then

            If CDate(Origem.Cells(i, colunaData).Value) >= dataInicial And _
               CDate(Origem.Cells(i, colunaData).Value) < dataFinal + 1 Then

                'Copiar registro completo
                Destino.Cells(linhaDestino, 1).Resize(1, ultimaColuna).Value = _
                Origem.Cells(i, 1).Resize(1, ultimaColuna).Value

                linhaDestino = linhaDestino + 1

            End If

        End If

    Next i

'Tornar planilha visível e ativa

Destino.Visible = xlSheetVisible

Destino.Activate

End Sub

