Attribute VB_Name = "Módulo1"
Option Explicit

' Variáveis Globais
Public linha_simulado As Long
Public nome_aba As String, nome_simulado As String, tipo_simulado As String
Public total_questoes As Long, coluna_ini As Long
Public num_turma As Long, nome_turma As String, data_apl As String

Sub atualizar_info_simulados()
Attribute atualizar_info_simulados.VB_Description = "1º passo: Atualiza todas as informações do simulado informado. ATENÇÃO: Verificar a linha do simulado na guia lista_simulados."
Attribute atualizar_info_simulados.VB_ProcData.VB_Invoke_Func = " \n14"
'
' atualizar_info_simulados Macro
' Atualiza todas as informações do simulado informado. ATENÇÃO: Verificar a linha do simulado na guia lista_simulados.
'
    'OBJETOS (Workbooks e Sheets)
    Dim wb As Workbook, wbTemp As Workbook
    Dim wsLista As Worksheet, wsSimulado As Worksheet
    Dim wsTemas As Worksheet, wsTeste As Worksheet
    
    'VARIÁVEIS DE CONTROLE E NÚMEROS
    Dim i As Long, j As Long
    
    'VARIÁVEIS DE TEXTO E DADOS
    Dim cod_assuntos_antes As String, cod_assuntos_depois As String, assuntos_depois As String
    Dim arr_gabarito() As String
    Dim arr_cod_assunto() As String
    
    'VARIÁVEIS DE INTERAÇÃO E BUSCA (Variant/VbMsgBox)
    Dim temasCSV As Variant, classifCSV As Variant, assuntos_antes As Variant
    Dim resposta_msgbox As VbMsgBoxResult
    
    Set wb = ThisWorkbook
    Set wsLista = wb.Sheets("lista_simulados")
    Set wsTemas = wb.Sheets("temas")
    
    'Solicita informações ao usuário
    On Error Resume Next
    linha_simulado = InputBox("Digite a linha do simulado:")
    On Error GoTo 0
    If linha_simulado < 1 Then Exit Sub
     
    Application.ScreenUpdating = False

    'Importa temas.csv
    temasCSV = Application.GetOpenFilename("CSV (*.csv), *.csv", Title:="Selecione o arquivo de TEMAS")
    If temasCSV = False Then Exit Sub
    
    wsTemas.Visible = xlSheetVisible
    wsTemas.Cells.Clear
    With wsTemas.QueryTables.Add(Connection:="TEXT;" & temasCSV, Destination:=wsTemas.Range("A1"))
        .TextFilePlatform = 65001
        .TextFileParseType = xlDelimited
        .TextFileCommaDelimiter = True
        .TextFileTextQualifier = xlTextQualifierDoubleQuote
        .Refresh BackgroundQuery:=False
    End With
    
    'Carrega informações da guia lista_simulados
    nome_simulado = wsLista.Cells(linha_simulado, 1).Value
    tipo_simulado = wsLista.Cells(linha_simulado, 2).Value
    total_questoes = wsLista.Cells(linha_simulado, 3).Value
    
    ReDim arr_gabarito(1 To total_questoes)
    For i = 1 To total_questoes
        arr_gabarito(i) = wsLista.Cells(linha_simulado, i + 3).Value
    Next i
    
    'Define nome da nova aba e verifica se já existe
    nome_aba = Left(IIf(UCase(tipo_simulado) <> "A", nome_simulado & " " & tipo_simulado, nome_simulado), 31)
    For Each wsTeste In wb.Worksheets
        If wsTeste.Name = nome_aba Then MsgBox "O simulado '" & nome_aba & "' já foi processado. A macro será encerrada.": Exit Sub
    Next wsTeste
    Set wsSimulado = wb.Sheets.Add(After:=wb.Sheets(wb.Sheets.Count))
    wsSimulado.Name = nome_aba
    
    'Importa a classificação das questões
    classifCSV = Application.GetOpenFilename("CSV (*.csv), *.csv", Title:="Selecione o arquivo de CLASSIFICAÇÃO")
    If classifCSV = False Then Exit Sub
    
    Workbooks.OpenText Filename:=classifCSV, Origin:=65001, DataType:=xlDelimited, _
        Comma:=True, TextQualifier:=xlTextQualifierDoubleQuote
    Set wbTemp = ActiveWorkbook
    wbTemp.Sheets(1).UsedRange.Copy wsSimulado.Range("Z1") 'Cola a classificação temporariamente na célula Z1
    wbTemp.Close SaveChanges:=False
    
    ' Preenche cabeçalhos e informações
    With wsSimulado
        .Range("A1").Value = "Simulado:"
        .Range("B1").Value = nome_simulado
        .Range("D1").Value = "Tipo:"
        .Range("E1").Value = tipo_simulado
        .Range("A2:E2").Value = Array("Questão", "Gabarito", "Matéria", "Código", "Assunto")
        
        For i = 1 To total_questoes
            .Cells(i + 2, 1).Value = i
            .Cells(i + 2, 2).Value = arr_gabarito(i)
            .Cells(i + 2, 3).Value = .Cells(i + 1, 27).Value
            cod_assuntos_antes = .Cells(i + 1, 28).Value
            
            If cod_assuntos_antes <> "" Then
                arr_cod_assunto = Split(cod_assuntos_antes, ",") 'Quando tem mais de um código para a mesma questão, divide e coloca no arr_cod_assunt
                assuntos_depois = ""
                
                For j = LBound(arr_cod_assunto) To UBound(arr_cod_assunto) 'Percorre todos os códigos do arr_cod_assunto
                    cod_assuntos_depois = Trim(arr_cod_assunto(j))
                    assuntos_antes = Application.VLookup(cod_assuntos_depois, wsTemas.Range("B:E"), 4, False)
                    
                    If IsError(assuntos_antes) Then assuntos_antes = "ASSUNTO NÃO ENCONTRADO"
                    assuntos_depois = assuntos_depois & IIf(assuntos_depois = "", "", vbLf) & assuntos_antes
                Next j
                .Cells(i + 2, 4).Value = Replace(cod_assuntos_antes, ",", vbLf)
                .Cells(i + 2, 5).Value = assuntos_depois
            End If
        Next i
        
        ' Limpeza e formatação da planilha "nome_aba"
        .Columns("Z:AB").Clear 'Apaga a classificação que foi colada na célula Z1 temporariamente
        .Range("A2:E" & total_questoes + 2).HorizontalAlignment = xlCenter
        .Range("A2:E" & total_questoes + 2).VerticalAlignment = xlCenter
        .Range("D:E").WrapText = True
        .Range("A2:E2").Font.Bold = True
        .Range("A1,D1").Font.Bold = True
        .Columns("A:D").AutoFit
        .Columns("E").ColumnWidth = 60
        .Rows.AutoFit
        .Range("E1").HorizontalAlignment = xlLeft
        With wsSimulado.Range("A2:E" & total_questoes + 2)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Borders.LineStyle = xlContinuous
            .Borders.Weight = xlThin
        End With
    End With
    
    ' Formatação da linha do simulado processado na guia lista_simulado
    With wsLista.Range(wsLista.Cells(linha_simulado, 1), wsLista.Cells(linha_simulado, 3))
        .Font.Bold = True
        .Font.Color = RGB(0, 176, 80)
    End With
    
    wsTemas.Visible = xlSheetHidden
    wb.Save
    Application.ScreenUpdating = True
    
    resposta_msgbox = MsgBox("Simulado '" & nome_aba & "' carregado com sucesso!" & vbCrLf & vbCrLf & _
           "Deseja fazer a análise das questões?", vbQuestion + vbYesNo, "Sucesso")

    If resposta_msgbox = vbYes Then
        Call analisar_questoes
    End If
End Sub

Sub analisar_questoes()
Attribute analisar_questoes.VB_Description = "2º passo: calcula o grau de dificuldade das questões com base nas notas dos alunos."
Attribute analisar_questoes.VB_ProcData.VB_Invoke_Func = " \n14"
'
' analisar_questoes Macro
' Calcula o grau de dificuldade das questões com base nas notas dos alunos.
'
    ' OBJETOS (Workbooks e Sheets)
    Dim wb As Workbook, wbResp As Workbook
    Dim wsSimulado As Worksheet, wsRespostas As Worksheet, wsLista As Worksheet
    
    'VARIÁVEIS DE CONTROLE E LINHAS
    Dim num_questao As Long, linha_aluno As Long, ultima_linha_resp As Long
    
    'VARIÁVEIS DE TEXTO E CAMINHOS
    Dim dificuldade_questao As String, resposta_aluno As String
    Dim gabarito As String, tipo_sim_aluno As String, nome_turma_analise As String
    
    'VARIÁVEIS NUMÉRICAS E LÓGICA
    Dim total_acertos As Long, total_alunos As Long
    Dim percentual As Double
    Dim arquivo_resp As Variant
    
    Set wb = ThisWorkbook
    Set wsLista = wb.Sheets("lista_simulados")
    Set wsRespostas = wb.Sheets("respostas")
    
    ' Verificações de Segurança
    ' Se a variável pública 'linha_simulado' estiver zerada, solicita ao usuário
    If linha_simulado < 1 Then
        On Error Resume Next
        linha_simulado = InputBox("Simulado não identificado. Digite a linha da guia 'lista_simulados':")
        On Error GoTo 0
        If linha_simulado < 1 Then Exit Sub
    End If
    
    ' Se a variável 'nome_aba' estiver vazia, reconstrói o nome baseado na linha do simulado
    If nome_aba = "" Then
        nome_simulado = wsLista.Cells(linha_simulado, 1).Value
        tipo_simulado = wsLista.Cells(linha_simulado, 2).Value
        nome_aba = Left(IIf(UCase(tipo_simulado) <> "A", nome_simulado & " " & tipo_simulado, nome_simulado), 31)
    End If
    
    ' Tenta definir a aba do simulado. Se não existir, avisa que precisa carregar antes.
    On Error Resume Next
    Set wsSimulado = wb.Sheets(nome_aba)
    On Error GoTo 0
    
    If wsSimulado Is Nothing Then
        MsgBox "As informações do simulado '" & nome_aba & "' não foram encontradas!" & vbCrLf & _
               "Carregue as informações do simulado antes de fazer a análise das questões.", vbCritical
        Exit Sub
    End If
    
    ' Coleta de informações
    num_turma = InputBox("Digite o número da turma:" & vbCrLf & _
                        "1 – Extensivo-Medicina" & vbCrLf & _
                        "2 – Turmas de Abril" & vbCrLf & _
                        "3 – Semi" & vbCrLf & _
                        "4 – Intensivo")
                        
    Select Case num_turma
        Case 1: nome_turma = "Extensivo-Medicina"
        Case 2: nome_turma = "Turmas de Abril"
        Case 3: nome_turma = "Semi"
        Case 4: nome_turma = "Intensivo"
        Case Else
            MsgBox "Opção de turma inválida! A macro será encerrada.", vbExclamation
            Exit Sub
    End Select
    
    data_apl = InputBox("Digite a data da aplicação do simulado para esta turma (DD/MM/AAAA):")
    If data_apl = "" Then Exit Sub
    
    ' Importação da Planilha de Respostas
    arquivo_resp = Application.GetOpenFilename("Arquivos de Excel (*.xlsx*), *.xlsx*", Title:="Selecione as RESPOSTAS DOS ALUNOS")
    If arquivo_resp = False Then Exit Sub
    Application.ScreenUpdating = False
    wsRespostas.Visible = xlSheetVisible
    wsRespostas.Cells.Clear
    Set wbResp = Workbooks.Open(arquivo_resp)
    wbResp.Sheets(1).UsedRange.Copy wsRespostas.Range("A1")
    wbResp.Close SaveChanges:=False
    
    ' Preparação das colunas na aba do simulado
    coluna_ini = wsSimulado.Cells(2, wsSimulado.Columns.Count).End(xlToLeft).Column + 1
    With wsSimulado
        .Cells(1, coluna_ini).Value = nome_turma
        .Range(.Cells(1, coluna_ini), .Cells(1, coluna_ini + 1)).Merge
        .Cells(2, coluna_ini).Value = "% Acerto"
        .Cells(2, coluna_ini + 1).Value = "Nível"
        
        ' Cálculo de acertos e nível de dificuldade das questões
        total_questoes = wsLista.Cells(linha_simulado, 3).Value
        ultima_linha_resp = wsRespostas.Cells(wsRespostas.Rows.Count, 1).End(xlUp).Row
    
        For num_questao = 1 To total_questoes
            total_acertos = 0
            total_alunos = 0
            gabarito = wsSimulado.Cells(num_questao + 2, 2).Value
            
            For linha_aluno = 2 To ultima_linha_resp
                tipo_sim_aluno = wsRespostas.Cells(linha_aluno, 15).Value
                
                If num_questao > 5 Or (num_questao <= 5 And UCase(tipo_sim_aluno) = UCase(tipo_simulado)) Then 'Questões de Inglês e Espanhol são calculadas individualmente
                    total_alunos = total_alunos + 1
                    resposta_aluno = wsRespostas.Cells(linha_aluno, 15 + num_questao).Value
                    If UCase(Trim(resposta_aluno)) = UCase(Trim(gabarito)) Then
                        total_acertos = total_acertos + 1
                    End If
                End If
            Next linha_aluno
            If total_alunos > 0 Then
                percentual = total_acertos / total_alunos
                Select Case percentual
                    Case 0 To 0.2
                        dificuldade_questao = "Muito difícil"
                    Case 0.2001 To 0.4
                        dificuldade_questao = "Difícil"
                    Case 0.4001 To 0.6
                        dificuldade_questao = "Regular"
                    Case 0.6001 To 0.8
                        dificuldade_questao = "Fácil"
                    Case Else
                        dificuldade_questao = "Muito fácil"
                End Select
                wsSimulado.Cells(num_questao + 2, coluna_ini).Value = percentual
                wsSimulado.Cells(num_questao + 2, coluna_ini).NumberFormat = "0.00%"
                wsSimulado.Cells(num_questao + 2, coluna_ini + 1).Value = dificuldade_questao
            Else
                wsSimulado.Cells(num_questao + 2, coluna_ini).Value = "N/A"
                wsSimulado.Cells(num_questao + 2, coluna_ini + 1).Value = "Sem dados"
            End If
        Next num_questao
    
        ' Formatação rápida das colunas novas
        wsSimulado.Columns(coluna_ini).AutoFit
        wsSimulado.Columns(coluna_ini + 1).AutoFit
        wsSimulado.Range(.Cells(1, coluna_ini), .Cells(2, coluna_ini + 1)).Font.Bold = True
        With wsSimulado.Range(.Cells(1, coluna_ini), .Cells(num_questao + 1, coluna_ini + 1))
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Borders.LineStyle = xlContinuous
            .Borders.Weight = xlThin
        End With
    End With

    If MsgBox("Análise das questões realizada, deseja gerar os relatórios dos alunos?", _
              vbQuestion + vbYesNo, "Confirmar Geração") = vbNo Then
        
        wsRespostas.Visible = xlSheetHidden ' Garante que a guia fique oculta ao sair
        wb.Save
        Application.ScreenUpdating = True
        Exit Sub
    Else
        Call gerar_relatorios
    End If
    
End Sub

Sub gerar_relatorios()
Attribute gerar_relatorios.VB_Description = "3º Passo: gera os relatórios de cada aluno da guia ""matriculas"", além de uma lista de presença."
Attribute gerar_relatorios.VB_ProcData.VB_Invoke_Func = " \n14"
'
' gerar_relatorios Macro
' Gera os relatórios de cada aluno da guia "matrículas"
'
    ' OBJETOS (Workbooks e Sheets)
    Dim wb As Workbook, wbAluno As Workbook
    Dim wsSimulado As Worksheet, wsRespostas As Worksheet, wsLista As Worksheet
    Dim wsMatriculas As Worksheet, wsSimuAluno As Worksheet, wsGeral As Worksheet
    Dim grafico As ChartObject
    
    'VARIÁVEIS DE CONTROLE E LINHAS
    Dim i_matricula As Long, i_resposta As Long
    Dim num_questao As Long, linha_questao As Long
    Dim ultima_linha_matricula As Long
    Dim ultima_linha_resposta As Long, coluna_ini As Long
    Dim coluna_presenca As Long, coluna_geral As Long, coluna_busca As Long
    
    'VARIÁVEIS DE TEXTO E CAMINHOS
    Dim dificuldade_questao As String
    Dim matricula_aluno As String, nome_aluno As String, cod_curso As String
    Dim caminho_base As String, arquivo_aluno As String
    Dim pasta_pdfs As String, pasta_relatorios As String, curso_extenso As String
    
    'VARIÁVEIS NUMÉRICAS E LÓGICA
    Dim acertos As Long
    Dim encontrou As Boolean
    
    Set wb = ThisWorkbook
    Set wsLista = wb.Sheets("lista_simulados")
    Set wsRespostas = wb.Sheets("respostas")
    
    
    Set wsMatriculas = wb.Sheets("matriculas")
    ultima_linha_matricula = wsMatriculas.Cells(wsMatriculas.Rows.Count, 1).End(xlUp).Row
    ultima_linha_resposta = wsRespostas.Cells(wsRespostas.Rows.Count, 1).End(xlUp).Row
    
    ' Verificações de Segurança
    ' Se a variável pública 'linha_simulado' estiver zerada, solicita ao usuário
    If linha_simulado < 1 Then
        On Error Resume Next
        linha_simulado = InputBox("Simulado não identificado. Digite a linha da guia 'lista_simulados':")
        On Error GoTo 0
        If linha_simulado < 1 Then Exit Sub
    End If
    
    ' Se a variável 'nome_aba' estiver vazia, reconstrói o nome baseado na linha do simulado
    If nome_aba = "" Then
        nome_simulado = wsLista.Cells(linha_simulado, 1).Value
        tipo_simulado = wsLista.Cells(linha_simulado, 2).Value
        nome_aba = Left(IIf(UCase(tipo_simulado) <> "A", nome_simulado & " " & tipo_simulado, nome_simulado), 31)
    End If
    Set wsSimulado = wb.Sheets(nome_aba)
    
    ' Se a variável 'num_turma' estiver vazia, pergunta de novo
    If num_turma = 0 Then
        num_turma = CLng(InputBox("Digite o número da turma:" & vbCrLf & _
                        "1 – Extensivo-Medicina" & vbCrLf & _
                        "2 – Turmas de Abril" & vbCrLf & _
                        "3 – Semi" & vbCrLf & _
                        "4 – Intensivo"))
    End If
    
    caminho_base = ThisWorkbook.Path
    pasta_relatorios = caminho_base & "\Relatórios alunos\"
    If Dir(pasta_relatorios, vbDirectory) = "" Then MkDir pasta_relatorios 'Se a pasta não existe, cria
    pasta_pdfs = caminho_base & "\" & nome_aba & " - " & nome_turma & "\"
    If Dir(pasta_pdfs, vbDirectory) = "" Then MkDir pasta_pdfs 'Se a pasta não existe, cria

    ' Cria a coluna para lista de presença do simulado na guia 'matriculas'
    coluna_presenca = 0
    For coluna_busca = 1 To wsMatriculas.Cells(1, wsMatriculas.Columns.Count).End(xlToLeft).Column
        If wsMatriculas.Cells(1, coluna_busca).Value = nome_aba Then
            coluna_presenca = coluna_busca
            Exit For
        End If
    Next coluna_busca
    If coluna_presenca = 0 Then
        coluna_presenca = wsMatriculas.Cells(1, wsMatriculas.Columns.Count).End(xlToLeft).Column + 1
        wsMatriculas.Cells(1, coluna_presenca).Value = nome_aba
    End If
    'Formatação da coluna de presença
    wsMatriculas.Columns(coluna_presenca).AutoFit
    With wsMatriculas.Range(wsMatriculas.Cells(1, coluna_presenca), wsMatriculas.Cells(ultima_linha_matricula, coluna_presenca))
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .HorizontalAlignment = xlCenter
    End With

    ' Seleciona os alunos da guia 'matriculas'
    For i_matricula = 2 To ultima_linha_matricula
        matricula_aluno = wsMatriculas.Cells(i_matricula, 1).Value
        nome_aluno = wsMatriculas.Cells(i_matricula, 2).Value
        cod_curso = wsMatriculas.Cells(i_matricula, 3).Value
        
        If AlunoPertenceAoCurso(cod_curso, num_turma) Then 'Function para saber se o código do aluno corresponde à turma informada para esse simulado.
            encontrou = False
            acertos = 0
            For i_resposta = 2 To ultima_linha_resposta
                If Trim(wsRespostas.Cells(i_resposta, 4).Value) = Trim(matricula_aluno) Then
                    encontrou = True
                    acertos = wsRespostas.Cells(i_resposta, 2).Value
                    Exit For
                End If
            Next i_resposta
            
            ' Registro na lista de presença e início do arquivo individual
            If encontrou = True Then
                wsMatriculas.Cells(i_matricula, coluna_presenca).Value = acertos
                arquivo_aluno = pasta_relatorios & matricula_aluno & " - " & nome_aluno & ".xlsx"
                
                ' Abre ou cria o relatório Excel do aluno
                If Dir(arquivo_aluno) <> "" Then
                    Set wbAluno = Workbooks.Open(arquivo_aluno)
                Else
                    Set wbAluno = Workbooks.Open(caminho_base & "\modelo.xlsx")
                    wbAluno.SaveAs Filename:=arquivo_aluno
                    With wbAluno.Sheets("geral")
                        .Unprotect Password:="teste"
                        .Range("B3").Value = nome_aluno
                        .Range("B4").Value = matricula_aluno
                        Select Case UCase(Trim(cod_curso))
                            Case "ET", "E5": curso_extenso = "Extensivo"
                            Case "MT", "M2": curso_extenso = "Medicina"
                            Case "T1", "T2": curso_extenso = "Turmas de Abril"
                            Case "S3", "S2": curso_extenso = "Semi"
                            Case "I4", "I5": curso_extenso = "Intensivo"
                            Case Else: curso_extenso = cod_curso
                        End Select
                        .Range("E4").Value = curso_extenso
                    End With
                End If
                
                ' Se a aba já existe no arquivo do aluno, apaga antes de criar a nova
                Set wsSimuAluno = Nothing
                On Error Resume Next
                Set wsSimuAluno = wbAluno.Sheets(Left(nome_aba, 31))
                On Error GoTo 0
                
                If Not wsSimuAluno Is Nothing Then
                    Application.DisplayAlerts = False ' Desativa o aviso de confirmação de exclusão
                    wbAluno.Worksheets(wsSimuAluno.Name).Delete
                    Application.DisplayAlerts = True  ' Reativa os avisos
                    Set wsSimuAluno = Nothing         ' Limpa a variável para a próxima etapa
                End If
                
                wbAluno.Sheets("nome_simulado").Visible = xlSheetVisible
                wbAluno.Sheets("nome_simulado").Copy After:=wbAluno.Sheets(wbAluno.Sheets.Count)
                Set wsSimuAluno = wbAluno.ActiveSheet
                wsSimuAluno.Name = Left(nome_aba, 31)
                wbAluno.Sheets("nome_simulado").Visible = xlSheetHidden
                wsSimuAluno.Visible = xlSheetVisible
                With wbAluno.ActiveSheet
                    .Name = Left(nome_aba, 31)
                    .Protect Password:="luna", UserInterfaceOnly:=True
                    .Range("A1").Value = nome_simulado
                    .Range("B3").Value = nome_aluno
                    .Range("G3").Value = matricula_aluno
                    .Range("B4").Value = data_apl
                    linha_questao = 7
                    For num_questao = 1 To total_questoes
                        Dim respAluno As String: respAluno = wsRespostas.Cells(i_resposta, 15 + num_questao).Value
                        Dim gabaritoOficial As String: gabaritoOficial = wsSimulado.Cells(num_questao + 2, 2).Value
                        
                        If UCase(Trim(respAluno)) <> UCase(Trim(gabaritoOficial)) Then
                            .Cells(linha_questao, 1).Value = num_questao
                            .Cells(linha_questao, 2).Value = respAluno
                            .Cells(linha_questao, 3).Value = gabaritoOficial
                            .Cells(linha_questao, 4).Value = wsSimulado.Cells(num_questao + 2, 3).Value ' Matéria
                            .Cells(linha_questao, 5).Value = wsSimulado.Cells(num_questao + 2, 5).Value ' Assunto
                            .Cells(linha_questao, 6).Value = wsSimulado.Cells(num_questao + 2, coluna_ini + 1).Value ' Dificuldade
                            linha_questao = linha_questao + 1
                        End If
                    Next num_questao
                    
                    ' Formatação da guia 'nome_aba' do aluno
                    With .Range(.Cells(7, 1), .Cells(linha_questao - 1, 7))
                        .Borders.LineStyle = xlContinuous
                        .Borders.Weight = xlThin
                        .VerticalAlignment = xlCenter
                    End With
                    .Columns("A").ColumnWidth = 16.29   ' Questão
                    .Columns("B").ColumnWidth = 8.29  ' Resposta
                    .Columns("C").ColumnWidth = 8  ' Gabarito
                    .Columns("D").ColumnWidth = 9.29  ' Matéria
                    .Columns("E").ColumnWidth = 35  ' Assunto
                    .Columns("F").ColumnWidth = 10.86  ' Dificuldade
                    .Columns("G").ColumnWidth = 12  ' Tipo do erro
                    .Columns("H").ColumnWidth = 2   ' Espaço vazio
                    .Columns("I").ColumnWidth = 21  ' Legenda
                    .Range("A7:F500").WrapText = True
                    .Cells.Locked = True
                    .Range("G7:G500").Locked = False
                        
                    Set wsGeral = wbAluno.Sheets("geral")
                    coluna_geral = wsGeral.Cells(6, wsGeral.Columns.Count).End(xlToLeft).Column + 1
                    If coluna_geral < 2 Then coluna_geral = 2
                    
                    ' Criação da coluna para consolidação dos dados que irão para o gráfico.
                    wsGeral.Cells(6, coluna_geral).Value = nome_aba
                    wsGeral.Cells(7, coluna_geral).Formula = "=COUNTIF('" & wsSimuAluno.Name & "'!G:G, 1)"
                    wsGeral.Cells(8, coluna_geral).Formula = "=COUNTIF('" & wsSimuAluno.Name & "'!G:G, 2)"
                    wsGeral.Cells(9, coluna_geral).Formula = "=COUNTIF('" & wsSimuAluno.Name & "'!G:G, 3)"
                    wsGeral.Cells(10, coluna_geral).Formula = "=COUNTIF('" & wsSimuAluno.Name & "'!G:G, 4)"
                    
                    ' Formatação da guia 'Geral' do aluno.
                    wsGeral.Columns(coluna_geral).AutoFit
                    With wsGeral.Range(wsGeral.Cells(6, coluna_geral), wsGeral.Cells(10, coluna_geral))
                        .Borders.LineStyle = xlContinuous
                        .Borders.Weight = xlThin
                        .VerticalAlignment = xlCenter
                    End With
                    wsGeral.Columns("B:Z").AutoFit
                    
                    ' Atualização do gráfico
                    If wsGeral.ChartObjects.Count > 0 Then
                        Set grafico = wsGeral.ChartObjects(1)
                        grafico.Chart.SetSourceData Source:=wsGeral.Range(wsGeral.Cells(6, 2), wsGeral.Cells(10, coluna_geral))
                    End If
                    
                    ' Gera PDF da aba atual
                    With .PageSetup
                        .Orientation = xlLandscape
                        .PrintArea = "$A$1:$I$40"
                        .Zoom = False
                        .FitToPagesWide = 1
                        .FitToPagesTall = False
                        .CenterHorizontally = True
                        .CenterVertically = False ' Mantém a tabela no topo da folha
                    End With
                    .ExportAsFixedFormat Type:=xlTypePDF, Filename:=pasta_pdfs & matricula_aluno & " - " & nome_aluno & ".pdf"
                End With
                
                wbAluno.Close SaveChanges:=True
            Else
                wsMatriculas.Cells(i_matricula, coluna_presenca).Value = "AUSENTE"
                wsMatriculas.Cells(i_matricula, coluna_presenca).Font.Color = vbRed
                wsMatriculas.Columns(coluna_presenca).AutoFit
            End If
        End If
    Next i_matricula
    
    wb.Save
    wsRespostas.Visible = xlSheetHidden
    Application.ScreenUpdating = True
    MsgBox "Relatórios concluídos!", vbInformation
End Sub

Function AlunoPertenceAoCurso(codAluno As String, numTurmaSelecionada As Long) As Boolean
    Dim listaEfetiva As String
    
    Select Case numTurmaSelecionada
        Case 1: listaEfetiva = "|ET|E5|MT|M2|" ' Extensivo-Medicina
        Case 2: listaEfetiva = "|T1|T2|"       ' Turmas de Abril
        Case 3: listaEfetiva = "|S3|S2|"       ' Semi
        Case 4: listaEfetiva = "|I4|I5|"       ' Intensivo
        Case Else: listaEfetiva = ""
    End Select
    
    ' Usamos os pipes (|) para garantir que "T1" não seja confundido com "T10", por exemplo
    AlunoPertenceAoCurso = (InStr(1, listaEfetiva, "|" & Trim(codAluno) & "|", vbTextCompare) > 0)
End Function
