Attribute VB_Name = "RenovarCUST4"
'==============================================================================
' Modulo: RenovarCUST4
'
' Renova a data de validade dos registros da J_1BNFE_CUST4 (Configuracao do
' documento fiscal eletronico - DRC) via SAP GUI Scripting, em 2 etapas:
'
'   ETAPA 1 - CRIAR : para cada linha da aba "Data", entra na filial, seleciona
'             o registro do modelo com a DATA ANTIGA, "Criar com copia" e grava
'             com a NOVA DATA (salva linha a linha, como no ciclo anterior).
'   ETAPA 2 - EXCLUIR: so depois que TODAS as linhas da etapa 1 estao "OK",
'             exclui os registros com a DATA ANTIGA (salva 1 vez por empresa).
'
' Parametros (datas, request, validacao) ficam na aba "Painel".
' Status de cada linha: aba "Data" colunas J..M. Historico: aba "Log".
'
' Seguranca:
'   - Com "Validar na grade" = SIM, a macro LE o modelo e a data de cada linha
'     da grade antes de copiar/excluir. So exclui um registro antigo se o
'     registro novo do mesmo modelo existir. Se ja existir o novo, nao copia
'     de novo (pode reexecutar o Start sem duplicar nada).
'   - Linhas ja "OK" sao puladas: se parar no meio, e so clicar Start de novo.
'
' Navegacao SPRO / tela de filiais / estrutura de dialogo reaproveitada da
' gravacao usada no ciclo 08.05.2026 -> 01.09.2026 (AtualizarDatasNFe_v11 e
' ExcluirDatasAntigas).
'==============================================================================
Option Explicit

Private Const SH_PAINEL As String = "Painel"
Private Const SH_DATA As String = "Data"
Private Const SH_LOG As String = "Log"

Private Const COL_EMP As Long = 1
Private Const COL_FIL As Long = 2
Private Const COL_MOD As Long = 3
Private Const COL_ST_CRIA As Long = 10   ' J
Private Const COL_HR_CRIA As Long = 11   ' K
Private Const COL_ST_EXCL As Long = 12   ' L
Private Const COL_HR_EXCL As Long = 13   ' M

' Celulas de parametro na aba Painel
Private Const CEL_DATA_ANTIGA As String = "C6"
Private Const CEL_NOVA_DATA As String = "C7"
Private Const CEL_REQUEST As String = "C8"
Private Const CEL_VALIDAR As String = "C9"

Private Const TBL_FILIAIS As String = "wnd[0]/usr/tblSAPLJ1BVTCTRL_J_1BBRANCV"
Private Const TBL_MODELOS As String = "wnd[0]/usr/tblSAPLJ_1BNFE_CUST02TCTRL_J_1BNFE_CUST4_1V"
Private Const FLD_VALIDFROM As String = "wnd[0]/usr/ctxtJ_1BNFE_CUST4_1V-VALIDFROM"

Private gSession As Object
Private gDataAntiga As String
Private gNovaData As String
Private gRequest As String
Private gValidar As Boolean

'==============================================================================
' BOTAO START: Etapa 1 (criar) e, se tudo OK, Etapa 2 (excluir)
'==============================================================================
Public Sub Iniciar()

    If Not CarregarParametros() Then Exit Sub

    Dim total As Long
    total = TotalLinhas()

    If MsgBox("Executar a renovacao da J_1BNFE_CUST4?" & vbCrLf & vbCrLf & _
              "Registros na aba Data: " & total & vbCrLf & _
              "Data antiga (sera EXCLUIDA): " & gDataAntiga & vbCrLf & _
              "Nova data (sera CRIADA): " & gNovaData & vbCrLf & _
              "Request: " & IIf(gRequest = "", "(nenhuma)", gRequest) & vbCrLf & _
              "Validar na grade: " & IIf(gValidar, "SIM", "NAO") & vbCrLf & vbCrLf & _
              "Etapa 1 cria todos os registros novos. A Etapa 2 (exclusao) so roda" & vbCrLf & _
              "se TODAS as linhas da Etapa 1 ficarem OK." & vbCrLf & vbCrLf & _
              "Deixe o SAP logado no ambiente/mandante correto e nao mexa nele durante a execucao.", _
              vbQuestion + vbYesNo, "Renovar CUST4") <> vbYes Then Exit Sub

    If Not ConectarSAP() Then Exit Sub

    Dim t0 As Date
    t0 = Now
    RegistrarLog "START", "", "", "", 0, "Inicio. Antiga=" & gDataAntiga & " Nova=" & gNovaData & " Request=" & gRequest

    ExecutarCriacao "", ""

    Dim pend As Long
    pend = ContarNaoOK(COL_ST_CRIA, "", "")
    If pend > 0 Then
        Application.StatusBar = False
        RegistrarLog "START", "", "", "", 0, "Etapa 1 terminou com " & pend & " linha(s) sem OK. Exclusao NAO executada."
        ThisWorkbook.Save
        MsgBox "Etapa 1 (criacao) terminou com " & pend & " linha(s) sem OK." & vbCrLf & vbCrLf & _
               "A Etapa 2 (exclusao da data " & gDataAntiga & ") NAO foi executada." & vbCrLf & _
               "Veja a coluna J da aba Data e a aba Log, corrija e clique Start de novo" & vbCrLf & _
               "(as linhas ja OK sao puladas).", vbExclamation, "Renovar CUST4"
        Exit Sub
    End If

    ExecutarExclusao "", ""

    Application.StatusBar = False
    Dim pendExcl As Long
    pendExcl = ContarNaoOK(COL_ST_EXCL, "", "")
    RegistrarLog "START", "", "", "", 0, "Fim. Pendentes na exclusao: " & pendExcl & ". Duracao: " & Format(Now - t0, "hh:mm:ss")
    ThisWorkbook.Save

    MsgBox "Processamento concluido em " & Format(Now - t0, "hh:mm:ss") & "." & vbCrLf & vbCrLf & _
           "Criacao OK: " & (total - ContarNaoOK(COL_ST_CRIA, "", "")) & " de " & total & vbCrLf & _
           "Exclusao OK: " & (total - pendExcl) & " de " & total & vbCrLf & vbCrLf & _
           IIf(pendExcl > 0, "Ha pendencias na exclusao: veja a coluna L e a aba Log e clique Start de novo.", _
               "Ficaram apenas os registros com a data " & gNovaData & "."), _
           IIf(pendExcl > 0, vbExclamation, vbInformation), "Renovar CUST4"

End Sub

'==============================================================================
' Botoes auxiliares
'==============================================================================
Public Sub SoEtapa1_Criar()
    If Not CarregarParametros() Then Exit Sub
    If MsgBox("Executar SO a Etapa 1 (criar registros com " & gNovaData & ")?", vbQuestion + vbYesNo, "Renovar CUST4") <> vbYes Then Exit Sub
    If Not ConectarSAP() Then Exit Sub
    ExecutarCriacao "", ""
    Application.StatusBar = False
    ThisWorkbook.Save
    MsgBox "Etapa 1 concluida. Linhas sem OK: " & ContarNaoOK(COL_ST_CRIA, "", ""), vbInformation, "Renovar CUST4"
End Sub

Public Sub SoEtapa2_Excluir()
    If Not CarregarParametros() Then Exit Sub
    Dim pend As Long
    pend = ContarNaoOK(COL_ST_CRIA, "", "")
    If MsgBox("Executar SO a Etapa 2 (EXCLUIR registros com " & gDataAntiga & ")?" & vbCrLf & vbCrLf & _
              IIf(pend > 0, "ATENCAO: " & pend & " linha(s) ainda sem OK na criacao. As filiais dessas linhas serao puladas." & vbCrLf & vbCrLf, "") & _
              "Confirma?", vbExclamation + vbYesNo + vbDefaultButton2, "Renovar CUST4") <> vbYes Then Exit Sub
    If Not ConectarSAP() Then Exit Sub
    ExecutarExclusao "", ""
    Application.StatusBar = False
    ThisWorkbook.Save
    MsgBox "Etapa 2 concluida. Linhas sem OK na exclusao: " & ContarNaoOK(COL_ST_EXCL, "", ""), vbInformation, "Renovar CUST4"
End Sub

Public Sub TesteUmaFilial()
    If Not CarregarParametros() Then Exit Sub

    Dim emp As String, fil As String
    emp = UCase(Trim(InputBox("Empresa da filial de teste (ex.: CBSI):", "Teste 1 filial")))
    If emp = "" Then Exit Sub
    fil = UCase(Trim(InputBox("Local de negocios (filial) de teste (ex.: 7701):", "Teste 1 filial")))
    If fil = "" Then Exit Sub

    If ContarLinhas(emp, fil) = 0 Then
        MsgBox "Nenhuma linha na aba Data para " & emp & " / " & fil & ".", vbExclamation, "Teste 1 filial"
        Exit Sub
    End If

    If Not ConectarSAP() Then Exit Sub

    ExecutarCriacao emp, fil
    Application.StatusBar = False
    ThisWorkbook.Save

    If ContarNaoOK(COL_ST_CRIA, emp, fil) > 0 Then
        MsgBox "Criacao com erro para " & emp & " / " & fil & ". Veja a coluna J e a aba Log.", vbExclamation, "Teste 1 filial"
        Exit Sub
    End If

    If MsgBox("Criacao OK para " & emp & " / " & fil & "." & vbCrLf & _
              "Confira no SAP que existem os registros com " & gNovaData & "." & vbCrLf & vbCrLf & _
              "Excluir agora os registros com " & gDataAntiga & " DESSA filial?", _
              vbQuestion + vbYesNo + vbDefaultButton2, "Teste 1 filial") <> vbYes Then Exit Sub

    ExecutarExclusao emp, fil
    Application.StatusBar = False
    ThisWorkbook.Save
    MsgBox "Teste concluido para " & emp & " / " & fil & ". Status da exclusao na coluna L. Confira no SAP.", vbInformation, "Teste 1 filial"
End Sub

Public Sub LimparStatus()
    If MsgBox("Limpar os status (colunas J a M) da aba Data?" & vbCrLf & _
              "Use so antes de comecar um ciclo novo.", vbQuestion + vbYesNo + vbDefaultButton2, "Renovar CUST4") <> vbYes Then Exit Sub
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SH_DATA)
    Dim lastRow As Long
    lastRow = UltimaLinha(ws)
    If lastRow >= 2 Then ws.Range(ws.Cells(2, COL_ST_CRIA), ws.Cells(lastRow, COL_HR_EXCL)).ClearContents
    RegistrarLog "LIMPAR", "", "", "", 0, "Status limpos pelo usuario"
End Sub

'==============================================================================
' ETAPA 1 - CRIACAO (linha a linha, salva a cada registro)
'==============================================================================
Private Sub ExecutarCriacao(filtroEmp As String, filtroFil As String)

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SH_DATA)
    Dim lastRow As Long, i As Long, j As Long
    lastRow = UltimaLinha(ws)

    Dim emp As String, fil As String, modelo As String
    Dim posCalc As Long, resultado As String
    Dim feitos As Long, totalAlvo As Long

    totalAlvo = ContarLinhas(filtroEmp, filtroFil)

    For i = 2 To lastRow

        emp = Trim(CStr(ws.Cells(i, COL_EMP).Value))
        fil = Trim(CStr(ws.Cells(i, COL_FIL).Value))
        modelo = Trim(CStr(ws.Cells(i, COL_MOD).Value))

        If emp = "" Then GoTo Proxima
        If filtroEmp <> "" And (UCase(emp) <> filtroEmp Or UCase(fil) <> filtroFil) Then GoTo Proxima

        feitos = feitos + 1
        Application.StatusBar = "Etapa 1 - criando " & feitos & "/" & totalAlvo & ": " & emp & " / " & fil & " / modelo " & modelo

        If StatusOK(ws.Cells(i, COL_ST_CRIA).Value) Then GoTo Proxima

        ' Posicao calculada (usada so com "Validar na grade" = NAO):
        ' cada linha anterior da mesma filial ocupa 2 posicoes se ja foi
        ' copiada (antiga+nova) ou 1 se ainda nao foi.
        posCalc = 0
        For j = 2 To i - 1
            If Trim(CStr(ws.Cells(j, COL_EMP).Value)) = emp And Trim(CStr(ws.Cells(j, COL_FIL).Value)) = fil Then
                If StatusOK(ws.Cells(j, COL_ST_CRIA).Value) Then
                    posCalc = posCalc + 2
                Else
                    posCalc = posCalc + 1
                End If
            End If
        Next j

        On Error GoTo ErroLinha
        resultado = CriarRegistro(emp, fil, modelo, posCalc)
        On Error GoTo 0

        ws.Cells(i, COL_ST_CRIA).Value = resultado
        ws.Cells(i, COL_HR_CRIA).Value = Now
        RegistrarLog "CRIAR", emp, fil, modelo, i, resultado
        ThisWorkbook.Save

Proxima:
        On Error GoTo 0
        DoEvents
    Next i

    Exit Sub

ErroLinha:
    Dim msgErro As String
    msgErro = Err.Description
    ws.Cells(i, COL_ST_CRIA).Value = "ERRO: " & msgErro
    ws.Cells(i, COL_HR_CRIA).Value = Now
    RegistrarLog "CRIAR", emp, fil, modelo, i, "ERRO: " & msgErro
    FecharPopupsAbertos
    ThisWorkbook.Save
    Resume Proxima

End Sub

' Cria 1 registro (copia do registro antigo do modelo, com a nova data).
' Retorna o texto de status ou gera erro.
Private Function CriarRegistro(emp As String, fil As String, modelo As String, posCalc As Long) As String

    Dim tbl As Object
    Dim cenarioUnico As Boolean
    Dim linha As Long
    Dim dtAtual As String

    AbrirTelaFilial emp

    If Not SelecionarFilial(fil) Then
        Err.Raise vbObjectError + 101, , "filial " & fil & " nao encontrada na tela da empresa " & emp
    End If

    EntrarEstruturaCust4
    Set tbl = AcharTabelaModelos()

    If tbl Is Nothing Then
        ' Filial com um unico registro: o SAP abre direto a tela de detalhe
        cenarioUnico = True
        dtAtual = LerTexto(FLD_VALIDFROM)
        If gValidar Then
            If MesmaData(dtAtual, gNovaData) Then
                CriarRegistro = "OK (ja existia com " & gNovaData & ")"
                Exit Function
            End If
            If Not MesmaData(dtAtual, gDataAntiga) Then
                Err.Raise vbObjectError + 102, , "registro unico da filial esta com data '" & dtAtual & "' (esperado " & gDataAntiga & ")"
            End If
        End If
        session_press "wnd[0]/tbar[1]/btn[6]"        ' Criar com copia
    Else
        cenarioUnico = False
        If gValidar Then
            linha = LocalizarLinha(modelo, gNovaData)
            If linha = -2 Then Err.Raise vbObjectError + 103, , "nao consegui ler modelo/data na grade (mude 'Validar na grade' para NAO se o layout for diferente)"
            If linha >= 0 Then
                CriarRegistro = "OK (ja existia com " & gNovaData & ")"
                Exit Function
            End If
            linha = LocalizarLinha(modelo, gDataAntiga)
            If linha < 0 Then Err.Raise vbObjectError + 104, , "modelo " & modelo & " com data " & gDataAntiga & " nao encontrado na grade"
        Else
            linha = posCalc
        End If

        Set tbl = gSession.findById(TBL_MODELOS)
        tbl.verticalScrollbar.Position = 0
        Set tbl = gSession.findById(TBL_MODELOS)
        tbl.getAbsoluteRow(linha).Selected = True
        session_press "wnd[0]/tbar[1]/btn[6]"        ' Criar com copia
    End If

    ' Gravar a nova data no registro copiado
    gSession.findById(FLD_VALIDFROM).Text = gNovaData
    gSession.findById(FLD_VALIDFROM).SetFocus
    gSession.findById("wnd[0]").sendVKey 0
    ChecarErroSAP "apos informar a nova data"

    ' No cenario de 1 registro, voltar um nivel antes de salvar (gravacao original)
    If cenarioUnico Then
        On Error Resume Next
        gSession.findById("wnd[0]/tbar[0]/btn[3]").press
        On Error GoTo 0
    End If

    ' Salvar + request
    session_press "wnd[0]/tbar[0]/btn[11]"
    TratarPopupRequest
    ChecarErroSAP "ao salvar"

    CriarRegistro = "OK"

End Function

'==============================================================================
' ETAPA 2 - EXCLUSAO (agrupa por empresa; salva 1 vez por empresa)
'==============================================================================
Private Sub ExecutarExclusao(filtroEmp As String, filtroFil As String)

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SH_DATA)
    Dim lastRow As Long, i As Long
    lastRow = UltimaLinha(ws)

    Dim emp As String, fil As String
    Dim empresas As New Collection
    Dim grupos As Object                 ' emp -> Dictionary(fil -> Collection de linhas)
    Set grupos = CreateObject("Scripting.Dictionary")

    For i = 2 To lastRow
        emp = Trim(CStr(ws.Cells(i, COL_EMP).Value))
        fil = Trim(CStr(ws.Cells(i, COL_FIL).Value))
        If emp <> "" Then
            If filtroEmp = "" Or (UCase(emp) = filtroEmp And UCase(fil) = filtroFil) Then
                If Not grupos.Exists(emp) Then
                    grupos.Add emp, CreateObject("Scripting.Dictionary")
                    empresas.Add emp
                End If
                If Not grupos(emp).Exists(fil) Then grupos(emp).Add fil, New Collection
                grupos(emp)(fil).Add i
            End If
        End If
    Next i

    Dim vEmp As Variant, vFil As Variant, ln As Variant
    Dim aProcessar As Collection, pendentes As Collection
    Dim linhas As Collection
    Dim criadoOK As Boolean, jaExcluido As Boolean
    Dim resultado As String, msgErro As String
    Dim nEmp As Long, telaAberta As Boolean

    For Each vEmp In empresas
        emp = CStr(vEmp)
        nEmp = nEmp + 1

        ' Filiais desta empresa que precisam de exclusao
        Set aProcessar = New Collection
        For Each vFil In grupos(emp).Keys
            Set linhas = grupos(emp)(vFil)
            criadoOK = True
            jaExcluido = True
            For Each ln In linhas
                If Not StatusOK(ws.Cells(ln, COL_ST_CRIA).Value) Then criadoOK = False
                If Not StatusOK(ws.Cells(ln, COL_ST_EXCL).Value) Then jaExcluido = False
            Next ln
            If jaExcluido Then
                ' nada a fazer
            ElseIf Not criadoOK Then
                MarcarGrupo ws, linhas, "PULADO: criacao da filial nao esta toda OK"
            Else
                aProcessar.Add CStr(vFil)
            End If
        Next vFil

        If aProcessar.Count = 0 Then GoTo ProximaEmpresa

        Set pendentes = New Collection
        telaAberta = False
        fil = ""

        On Error GoTo ErroEmpresa
        AbrirTelaFilial emp
        telaAberta = True

        For Each vFil In aProcessar
            fil = CStr(vFil)
            Set linhas = grupos(emp)(fil)
            Application.StatusBar = "Etapa 2 - excluindo " & gDataAntiga & ": empresa " & emp & " (" & nEmp & "/" & empresas.Count & ") filial " & fil

            resultado = ExcluirFilial(ws, fil, linhas)
            If resultado = "JA_EXCLUIDO" Then
                MarcarGrupo ws, linhas, "OK (ja nao existia " & gDataAntiga & ")"
                RegistrarLog "EXCLUIR", emp, fil, "", 0, "Nada a excluir: registros " & gDataAntiga & " ja nao existem"
            Else
                MarcarGrupo ws, linhas, "EXCLUIDO - aguardando gravar"
                pendentes.Add linhas
            End If
        Next vFil
        fil = ""

        If pendentes.Count > 0 Then
            session_press "wnd[0]/tbar[0]/btn[11]"   ' Salvar 1 vez para a empresa
            TratarPopupRequest
            ChecarErroSAP "ao salvar exclusoes da empresa " & emp
            For Each ln In pendentes
                Set linhas = ln
                MarcarGrupo ws, linhas, "OK"
                RegistrarLog "EXCLUIR", emp, CStr(ws.Cells(linhas(1), COL_FIL).Value), "", 0, "Excluidos " & linhas.Count & " registro(s) " & gDataAntiga & " e gravado"
            Next ln
        End If
        On Error GoTo 0
        ThisWorkbook.Save

ProximaEmpresa:
        On Error GoTo 0
        DoEvents
    Next vEmp

    Exit Sub

ErroEmpresa:
    msgErro = Err.Description
    If fil <> "" Then
        Set linhas = grupos(emp)(fil)
        MarcarGrupo ws, linhas, "ERRO: " & msgErro
        RegistrarLog "EXCLUIR", emp, fil, "", 0, "ERRO: " & msgErro
    Else
        RegistrarLog "EXCLUIR", emp, "", "", 0, "ERRO na empresa: " & msgErro
    End If
    If Not pendentes Is Nothing Then
        For Each ln In pendentes
            Set linhas = ln
            MarcarGrupo ws, linhas, "VERIFICAR: exclusao pode nao ter sido gravada - clique Start de novo"
        Next ln
    End If
    FecharPopupsAbertos
    ThisWorkbook.Save
    Resume ProximaEmpresa

End Sub

' Marca para exclusao os registros antigos de 1 filial (sem salvar).
' Retorna "PENDENTE" (marcados, falta salvar) ou "JA_EXCLUIDO".
Private Function ExcluirFilial(ws As Worksheet, fil As String, linhas As Collection) As String

    Dim tbl As Object
    Dim posicoes As New Collection
    Dim k As Long, pNova As Long, pAnt As Long
    Dim modelo As String, dtAtual As String
    Dim p As Variant

    If Not SelecionarFilial(fil) Then
        Err.Raise vbObjectError + 201, , "filial " & fil & " nao encontrada na tela"
    End If

    EntrarEstruturaCust4
    Set tbl = AcharTabelaModelos()

    If tbl Is Nothing Then
        ' So existe 1 registro na filial
        dtAtual = LerTexto(FLD_VALIDFROM)
        If MesmaData(dtAtual, gNovaData) Then
            VoltarParaListaFiliais
            ExcluirFilial = "JA_EXCLUIDO"
            Exit Function
        End If
        Err.Raise vbObjectError + 202, , "filial tem so 1 registro (data '" & dtAtual & "'): registro novo nao encontrado, nada excluido"
    End If

    For k = 1 To linhas.Count
        modelo = Trim(CStr(ws.Cells(linhas(k), COL_MOD).Value))
        If gValidar Then
            pNova = LocalizarLinha(modelo, gNovaData)
            If pNova = -2 Then Err.Raise vbObjectError + 203, , "nao consegui ler modelo/data na grade (mude 'Validar na grade' para NAO se o layout for diferente)"
            If pNova = -1 Then Err.Raise vbObjectError + 204, , "modelo " & modelo & ": registro com " & gNovaData & " NAO encontrado - nada excluido nesta filial"
            pAnt = LocalizarLinha(modelo, gDataAntiga)
            If pAnt >= 0 Then posicoes.Add pAnt
        Else
            posicoes.Add 2 * (k - 1)
        End If
    Next k

    If posicoes.Count = 0 Then
        VoltarParaListaFiliais
        ExcluirFilial = "JA_EXCLUIDO"
        Exit Function
    End If

    Set tbl = gSession.findById(TBL_MODELOS)
    tbl.verticalScrollbar.Position = 0
    Set tbl = gSession.findById(TBL_MODELOS)
    For Each p In posicoes
        tbl.getAbsoluteRow(CLng(p)).Selected = True
    Next p

    session_press "wnd[0]/tbar[1]/btn[14]"           ' Excluir entrada
    ChecarErroSAP "ao excluir"

    VoltarParaListaFiliais
    ExcluirFilial = "PENDENTE"

End Function

'==============================================================================
' Navegacao SAP (mesma gravacao do ciclo anterior)
'==============================================================================
Private Function ConectarSAP() As Boolean
    Dim sapGui As Object, sapApp As Object, sapConn As Object
    On Error Resume Next
    Set gSession = Nothing
    Set sapGui = GetObject("SAPGUI")
    Set sapApp = sapGui.GetScriptingEngine
    Set sapConn = sapApp.Children(0)
    Set gSession = sapConn.Children(0)
    On Error GoTo 0
    If gSession Is Nothing Then
        MsgBox "Nao encontrei uma sessao do SAP GUI aberta." & vbCrLf & _
               "Abra o SAP, faca logon no ambiente correto e verifique se o Scripting esta habilitado (RZ11 sapgui/user_scripting e opcoes do SAP GUI).", _
               vbCritical, "Renovar CUST4"
        ConectarSAP = False
    Else
        ConectarSAP = True
    End If
End Function

' Sai e reentra do zero no SPRO, navega ate a atividade e filtra pela empresa
Private Sub AbrirTelaFilial(bukrs As String)

    FecharPopupsAbertos

    gSession.findById("wnd[0]").maximize
    gSession.findById("wnd[0]/tbar[0]/okcd").Text = "/nspro"
    gSession.findById("wnd[0]").sendVKey 0

    On Error Resume Next
    gSession.findById("wnd[1]/usr/btnSPOP-OPTION1").press
    On Error GoTo 0

    Dim tree As Object
    gSession.findById("wnd[0]/tbar[1]/btn[5]").press
    Set tree = gSession.findById("wnd[0]/usr/cntlTREE_CONTROL_CONTAINER/shellcont/shell")
    tree.expandNode "02  1      7"
    tree.topNode = "01  1      1"
    tree.expandNode "03  2     18"
    tree.topNode = "02  1      3"
    tree.expandNode "04  3      8"
    tree.topNode = "03  2      6"
    tree.expandNode "05  4      7"
    tree.topNode = "03  2      6"
    tree.selectItem "06  5      1", "2"
    tree.ensureVisibleHorizontalItem "06  5      1", "2"
    tree.clickLink "06  5      1", "2"

    ' Popup "Determinar area de trabalho": empresa
    On Error Resume Next
    gSession.findById("wnd[1]/usr/sub:SAPLSVIX:0100/ctxtD0100_FIELD_TAB-LOWER_LIMIT[0,37]").Text = bukrs
    On Error GoTo 0
    gSession.findById("wnd[1]/tbar[0]/btn[0]").press

    Dim tabela As Object
    On Error Resume Next
    Set tabela = gSession.findById(TBL_FILIAIS)
    On Error GoTo 0
    If tabela Is Nothing Then
        Err.Raise vbObjectError + 301, , "lista de filiais nao abriu para a empresa " & bukrs & " (" & LerStatusBar() & ")"
    End If

End Sub

' Seleciona a filial na lista (ja filtrada pela empresa)
Private Function SelecionarFilial(branch As String) As Boolean

    Dim tabela As Object
    Dim btnPosicionar As Object
    Dim visiveis As Long, r As Long, tentativas As Long
    Dim valor As String

    Set tabela = gSession.findById(TBL_FILIAIS)

    On Error Resume Next
    Set btnPosicionar = gSession.findById("wnd[0]/usr/btnVIM_POSI_PUSH")
    On Error GoTo 0

    If Not btnPosicionar Is Nothing Then
        btnPosicionar.press
        On Error Resume Next
        gSession.findById("wnd[1]/usr/sub:SAPLSPO4:0300/ctxtSVALD-VALUE[0,21]").Text = branch
        gSession.findById("wnd[1]").sendVKey 0
        On Error GoTo 0
    End If

    For tentativas = 0 To 30
        Set tabela = gSession.findById(TBL_FILIAIS)
        visiveis = tabela.VisibleRowCount
        If visiveis <= 0 Then visiveis = tabela.RowCount
        For r = 0 To visiveis - 1
            valor = ""
            On Error Resume Next
            valor = gSession.findById(TBL_FILIAIS & "/txtJ_1BBRANCV-BRANCH[0," & r & "]").Text
            On Error GoTo 0
            If Trim(valor) = branch Then
                On Error Resume Next
                tabela.getAbsoluteRow(tabela.verticalScrollbar.Position + r).Selected = True
                gSession.findById(TBL_FILIAIS & "/txtJ_1BBRANCV-BRANCH[0," & r & "]").SetFocus
                On Error GoTo 0
                SelecionarFilial = True
                Exit Function
            End If
        Next r
        If tentativas = 0 And tabela.verticalScrollbar.Position > 0 Then
            ' "Posicionar" nao achou na 1a tela: varre a lista desde o inicio
            tabela.verticalScrollbar.Position = 0
        Else
            If tabela.verticalScrollbar.Position >= tabela.verticalScrollbar.Maximum Then Exit For
            tabela.verticalScrollbar.Position = tabela.verticalScrollbar.Position + visiveis
        End If
    Next tentativas

    SelecionarFilial = False

End Function

' Entra na estrutura de dialogo "Configuracao documento fiscal eletronico"
Private Sub EntrarEstruturaCust4()
    gSession.findById("wnd[0]/tbar[1]/btn[38]").press
    gSession.findById("wnd[0]/shellcont/shell").selectItem "04", "Column1"
    gSession.findById("wnd[0]/shellcont/shell").ensureVisibleHorizontalItem "04", "Column1"
    gSession.findById("wnd[0]/shellcont/shell").doubleClickItem "04", "Column1"
End Sub

Private Function AcharTabelaModelos() As Object
    Dim t As Object
    On Error Resume Next
    Set t = gSession.findById(TBL_MODELOS)
    On Error GoTo 0
    Set AcharTabelaModelos = t
End Function

' Procura na grade a linha (posicao absoluta) do modelo com a data informada.
' Retorna -1 se nao achar e -2 se nao conseguir ler as colunas.
Private Function LocalizarLinha(modelo As String, dataProc As String) As Long

    Dim tbl As Object
    Dim c As Long, colMod As Long, colDat As Long
    Dim total As Long, visiveis As Long, a As Long, pos As Long
    Dim nome As String, vMod As String, vDat As String

    On Error GoTo Falha

    Set tbl = gSession.findById(TBL_MODELOS)
    colMod = -1
    colDat = -1
    For c = 0 To tbl.Columns.Count - 1
        nome = ""
        On Error Resume Next
        nome = UCase(tbl.GetCell(0, c).Name)
        On Error GoTo Falha
        If InStr(nome, "-MODEL") > 0 And colMod < 0 Then colMod = c
        If InStr(nome, "-VALIDFROM") > 0 And colDat < 0 Then colDat = c
    Next c
    If colMod < 0 Or colDat < 0 Then
        LocalizarLinha = -2
        Exit Function
    End If

    tbl.verticalScrollbar.Position = 0
    Set tbl = gSession.findById(TBL_MODELOS)
    total = tbl.RowCount
    visiveis = tbl.VisibleRowCount
    If visiveis <= 0 Then visiveis = 1
    pos = 0

    For a = 0 To total - 1
        If a >= pos + visiveis Then
            tbl.verticalScrollbar.Position = a
            Set tbl = gSession.findById(TBL_MODELOS)
            pos = tbl.verticalScrollbar.Position
        End If
        vMod = SoDigitos(LerCelula(tbl.GetCell(a - pos, colMod)))
        vDat = CStr(tbl.GetCell(a - pos, colDat).Text)
        If vMod <> "" And vMod = SoDigitos(modelo) And MesmaData(vDat, dataProc) Then
            LocalizarLinha = a
            Exit Function
        End If
    Next a

    LocalizarLinha = -1
    Exit Function

Falha:
    LocalizarLinha = -2

End Function

Private Function LerCelula(cel As Object) As String
    Dim v As String
    On Error Resume Next
    v = ""
    v = CStr(cel.Key)
    If Trim(v) = "" Then v = CStr(cel.Value)
    If Trim(v) = "" Then v = CStr(cel.Text)
    On Error GoTo 0
    ' Combo pode vir como "55 Nota fiscal eletronica": fica so o 1o pedaco
    v = Trim(v)
    If InStr(v, " ") > 0 Then v = Left(v, InStr(v, " ") - 1)
    LerCelula = v
End Function

' Confirma o popup de request de transporte, se aparecer
Private Sub TratarPopupRequest()

    Dim wndPopup As Object

    On Error Resume Next
    Set wndPopup = gSession.findById("wnd[1]")
    On Error GoTo 0
    If wndPopup Is Nothing Then Exit Sub

    If Len(gRequest) > 0 Then
        On Error Resume Next
        gSession.findById("wnd[1]/usr/ctxtDY_LDBID").Text = gRequest
        On Error GoTo 0
    End If
    wndPopup.findById("tbar[0]/btn[0]").press

    Set wndPopup = Nothing
    On Error Resume Next
    Set wndPopup = gSession.findById("wnd[1]")
    On Error GoTo 0
    If wndPopup Is Nothing Then Exit Sub

    wndPopup.sendVKey 0

    Set wndPopup = Nothing
    On Error Resume Next
    Set wndPopup = gSession.findById("wnd[1]")
    On Error GoTo 0
    If Not wndPopup Is Nothing Then
        Err.Raise vbObjectError + 401, , "popup nao fechou apos salvar (verifique a request " & gRequest & ") - registro pode nao ter sido gravado"
    End If

End Sub

' Volta (F3) ate a lista de filiais reaparecer
Private Sub VoltarParaListaFiliais()
    Dim tentativas As Long
    Dim tabela As Object
    For tentativas = 1 To 6
        Set tabela = Nothing
        On Error Resume Next
        Set tabela = gSession.findById(TBL_FILIAIS)
        On Error GoTo 0
        If Not tabela Is Nothing Then Exit Sub
        On Error Resume Next
        gSession.findById("wnd[0]/tbar[0]/btn[3]").press
        On Error GoTo 0
    Next tentativas
    Err.Raise vbObjectError + 501, , "nao consegui voltar para a lista de filiais"
End Sub

' Descarta popups/telas presas (F12)
Private Sub FecharPopupsAbertos()
    Dim tentativa As Long
    If gSession Is Nothing Then Exit Sub
    For tentativa = 1 To 3
        On Error Resume Next
        gSession.findById("wnd[0]").sendVKey 12
        On Error GoTo 0
    Next tentativa
End Sub

Private Sub session_press(id As String)
    gSession.findById(id).press
End Sub

Private Function LerTexto(id As String) As String
    On Error Resume Next
    LerTexto = ""
    LerTexto = CStr(gSession.findById(id).Text)
    On Error GoTo 0
End Function

Private Function LerStatusBar() As String
    On Error Resume Next
    LerStatusBar = ""
    LerStatusBar = CStr(gSession.findById("wnd[0]/sbar").Text)
    On Error GoTo 0
End Function

' Gera erro se a barra de status do SAP tiver mensagem de erro
Private Sub ChecarErroSAP(contexto As String)
    Dim tipo As String, texto As String
    On Error Resume Next
    tipo = ""
    texto = ""
    tipo = CStr(gSession.findById("wnd[0]/sbar").MessageType)
    texto = CStr(gSession.findById("wnd[0]/sbar").Text)
    On Error GoTo 0
    If tipo = "E" Or tipo = "A" Then
        Err.Raise vbObjectError + 601, , "SAP " & contexto & ": " & texto
    End If
End Sub

'==============================================================================
' Utilitarios Excel
'==============================================================================
Private Function CarregarParametros() As Boolean

    Dim wp As Worksheet
    Set wp = ThisWorkbook.Worksheets(SH_PAINEL)

    gDataAntiga = NormalizarData(wp.Range(CEL_DATA_ANTIGA).Value)
    gNovaData = NormalizarData(wp.Range(CEL_NOVA_DATA).Value)
    gRequest = UCase(Trim(CStr(wp.Range(CEL_REQUEST).Value)))
    gValidar = (UCase(Left(Trim(CStr(wp.Range(CEL_VALIDAR).Value)), 1)) <> "N")

    If gDataAntiga = "" Or gNovaData = "" Then
        MsgBox "Preencha na aba Painel a data antiga e a nova data no formato DD.MM.AAAA.", vbExclamation, "Renovar CUST4"
        CarregarParametros = False
        Exit Function
    End If
    If SoDigitos(gDataAntiga) = SoDigitos(gNovaData) Then
        MsgBox "A data antiga e a nova data estao iguais.", vbExclamation, "Renovar CUST4"
        CarregarParametros = False
        Exit Function
    End If

    If gRequest = "" Then
        gRequest = UCase(Trim(InputBox("Informe a request de customizing (ex.: CD1K9A....)." & vbCrLf & _
                                      "Deixe em branco so se o ambiente nao pedir request.", "Request de transporte")))
        If gRequest <> "" Then wp.Range(CEL_REQUEST).Value = gRequest
    End If

    If ThisWorkbook.ReadOnly Then
        MsgBox "A planilha esta somente leitura. Salve uma copia local (ou clique em Habilitar Edicao) antes, pois o status e gravado a cada linha.", vbExclamation, "Renovar CUST4"
        CarregarParametros = False
        Exit Function
    End If

    CarregarParametros = True

End Function

Private Function NormalizarData(v As Variant) As String
    Dim s As String
    If IsDate(v) And VarType(v) = vbDate Then
        NormalizarData = Format(v, "dd.mm.yyyy")
        Exit Function
    End If
    s = Trim(CStr(v))
    s = Replace(s, "/", ".")
    s = Replace(s, "-", ".")
    If s Like "##.##.####" Then
        NormalizarData = s
    ElseIf s Like "########" Then
        NormalizarData = Left(s, 2) & "." & Mid(s, 3, 2) & "." & Right(s, 4)
    Else
        NormalizarData = ""
    End If
End Function

Private Function MesmaData(a As String, b As String) As Boolean
    MesmaData = (SoDigitos(a) <> "" And SoDigitos(a) = SoDigitos(b))
End Function

Private Function SoDigitos(s As String) As String
    Dim i As Long, ch As String, r As String
    For i = 1 To Len(s)
        ch = Mid(s, i, 1)
        If ch >= "0" And ch <= "9" Then r = r & ch
    Next i
    SoDigitos = r
End Function

Private Function StatusOK(v As Variant) As Boolean
    StatusOK = (UCase(Left(Trim(CStr(v)), 2)) = "OK")
End Function

Private Function UltimaLinha(ws As Worksheet) As Long
    UltimaLinha = ws.Cells(ws.Rows.Count, COL_EMP).End(xlUp).Row
End Function

Private Function TotalLinhas() As Long
    TotalLinhas = ContarLinhas("", "")
End Function

Private Function ContarLinhas(filtroEmp As String, filtroFil As String) As Long
    Dim ws As Worksheet, i As Long, n As Long
    Set ws = ThisWorkbook.Worksheets(SH_DATA)
    For i = 2 To UltimaLinha(ws)
        If Trim(CStr(ws.Cells(i, COL_EMP).Value)) <> "" Then
            If filtroEmp = "" Then
                n = n + 1
            ElseIf UCase(Trim(CStr(ws.Cells(i, COL_EMP).Value))) = filtroEmp And UCase(Trim(CStr(ws.Cells(i, COL_FIL).Value))) = filtroFil Then
                n = n + 1
            End If
        End If
    Next i
    ContarLinhas = n
End Function

Private Function ContarNaoOK(coluna As Long, filtroEmp As String, filtroFil As String) As Long
    Dim ws As Worksheet, i As Long, n As Long
    Set ws = ThisWorkbook.Worksheets(SH_DATA)
    For i = 2 To UltimaLinha(ws)
        If Trim(CStr(ws.Cells(i, COL_EMP).Value)) <> "" Then
            If filtroEmp = "" Or (UCase(Trim(CStr(ws.Cells(i, COL_EMP).Value))) = filtroEmp And UCase(Trim(CStr(ws.Cells(i, COL_FIL).Value))) = filtroFil) Then
                If Not StatusOK(ws.Cells(i, coluna).Value) Then n = n + 1
            End If
        End If
    Next i
    ContarNaoOK = n
End Function

Private Sub MarcarGrupo(ws As Worksheet, linhas As Collection, status As String)
    Dim ln As Variant
    For Each ln In linhas
        ws.Cells(ln, COL_ST_EXCL).Value = status
        ws.Cells(ln, COL_HR_EXCL).Value = Now
    Next ln
End Sub

Private Sub RegistrarLog(etapa As String, emp As String, fil As String, modelo As String, linhaExcel As Long, msg As String)
    Dim wl As Worksheet, r As Long
    On Error Resume Next
    Set wl = ThisWorkbook.Worksheets(SH_LOG)
    On Error GoTo 0
    If wl Is Nothing Then Exit Sub
    r = wl.Cells(wl.Rows.Count, 1).End(xlUp).Row + 1
    If r < 2 Then r = 2
    wl.Cells(r, 1).Value = Now
    wl.Cells(r, 2).Value = etapa
    wl.Cells(r, 3).Value = emp
    wl.Cells(r, 4).Value = fil
    wl.Cells(r, 5).Value = modelo
    If linhaExcel > 0 Then wl.Cells(r, 6).Value = linhaExcel
    wl.Cells(r, 7).Value = msg
End Sub
