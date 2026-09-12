Attribute VB_Name = "AtualizarDatasNFe_v11"
'==============================================================================
' Macro: AtualizarDatasNFe_v11
'
' Baseado na gravacao mais recente: entre um modelo NF e outro DA MESMA FILIAL
' tambem e necessario salvar e sair/reentrar (nao da para copiar os dois
' modelos na mesma tela antes de salvar). Por isso agora processamos LINHA A
' LINHA do Excel (nao mais agrupado por filial); cada linha = 1 ciclo completo:
' sair e reentrar no SPRO, filtrar pela empresa, selecionar a filial, entrar
' na estrutura, localizar a posicao certa do modelo na grade (ou tela unica
' se so tiver 1 modelo), Criar com copia, gravar a nova data, salvar e
' confirmar popup.
'
' A posicao do modelo dentro da grade e calculada como:
'    posicao = 2 * k
' onde k = indice do modelo dentro da filial (0 para o 1o modelo daquela
' filial no Excel, 1 para o 2o, 2 para o 3o, etc.) - isso vale porque cada
' modelo anterior ja foi salvo antes de processar o proximo.
'
' AJUSTAR ANTES DE RODAR:
'   - NOVA_DATA_VALIDADE
'   - REQUEST_TRANSPORTE
'   - Testar com TesteUmaFilial (roda so as linhas de 1 filial de teste)
'==============================================================================

Sub AtualizarDatasNFe_v11()

    Dim application As Object
    Dim connection As Object
    Dim session As Object
    Dim SapGuiAuto As Object

    Dim wsData As Worksheet
    Dim lastRow As Long, i As Long
    Dim bukrs As String, branch As String
    Dim totalOk As Long, totalErro As Long, totalPulado As Long

    Const NOVA_DATA_VALIDADE As String = "01.09.2026"
    Const REQUEST_TRANSPORTE As String = "CD1K9A450X"
    Const COL_STATUS As Long = 10
    Const COL_HORA As Long = 11

    If application Is Nothing Then
        Set SapGuiAuto = GetObject("SAPGUI")
        Set application = SapGuiAuto.GetScriptingEngine
    End If
    If connection Is Nothing Then
        Set connection = application.Children(0)
    End If
    If session Is Nothing Then
        Set session = connection.Children(0)
    End If

    Set wsData = ThisWorkbook.Sheets("Data")
    lastRow = wsData.Cells(wsData.Rows.Count, 1).End(xlUp).Row

    If Trim(wsData.Cells(1, COL_STATUS).Value) = "" Then wsData.Cells(1, COL_STATUS).Value = "Status"
    If Trim(wsData.Cells(1, COL_HORA).Value) = "" Then wsData.Cells(1, COL_HORA).Value = "Hora"

    totalOk = 0
    totalErro = 0
    totalPulado = 0

    ' Contador de posicao (k) de cada modelo dentro da sua filial
    Dim contador As Object
    Set contador = CreateObject("Scripting.Dictionary")
    Dim chave As String, k As Long

    For i = 2 To lastRow

        bukrs = Trim(wsData.Cells(i, 1).Value)
        branch = Trim(wsData.Cells(i, 2).Value)
        chave = bukrs & "|" & branch

        If Not contador.Exists(chave) Then
            contador.Add chave, 0
        Else
            contador(chave) = contador(chave) + 1
        End If
        k = contador(chave)

        If UCase(Trim(wsData.Cells(i, COL_STATUS).Value)) = "OK" Then
            totalPulado = totalPulado + 1
            GoTo ProximaLinha
        End If

        On Error GoTo ErroLinha

        ' 1) Sair e reentrar do zero, navegar e filtrar pela empresa
        AbrirTelaFilial session, bukrs

        ' 2) Selecionar a filial
        If Not SelecionarFilial(session, branch) Then
            wsData.Cells(i, COL_STATUS).Value = "ERRO: filial nao encontrada na tela"
            wsData.Cells(i, COL_HORA).Value = Now
            totalErro = totalErro + 1
            GoTo ProximaLinha
        End If

        ' 3) Entrar na estrutura de dialogo
        session.findById("wnd[0]/tbar[1]/btn[38]").press
        session.findById("wnd[0]/shellcont/shell").selectItem "04", "Column1"
        session.findById("wnd[0]/shellcont/shell").ensureVisibleHorizontalItem "04", "Column1"
        session.findById("wnd[0]/shellcont/shell").doubleClickItem "04", "Column1"

        ' 4) Detectar cenario: grade com varios modelos, ou registro unico
        Dim tblModelos As Object
        On Error Resume Next
        Set tblModelos = Nothing
        Set tblModelos = session.findById("wnd[0]/usr/tblSAPLJ_1BNFE_CUST02TCTRL_J_1BNFE_CUST4_1V")
        On Error GoTo ErroLinha

        Dim cenarioUnico As Boolean
        If tblModelos Is Nothing Then
            ' Cenario 1 modelo: registro unico
            cenarioUnico = True
            session.findById("wnd[0]/tbar[1]/btn[6]").press
        Else
            ' Cenario grade: selecionar a posicao certa (2*k) e o combo correspondente
            cenarioUnico = False
            Dim posicao As Long
            posicao = 2 * k
            tblModelos.getAbsoluteRow(posicao).Selected = True
            On Error Resume Next
            session.findById("wnd[0]/usr/tblSAPLJ_1BNFE_CUST02TCTRL_J_1BNFE_CUST4_1V/cmbJ_1BNFE_CUST4_1V-MODEL[0," & posicao & "]").setFocus
            On Error GoTo ErroLinha
            session.findById("wnd[0]/tbar[1]/btn[6]").press
        End If

        ' 5) Gravar a nova data
        session.findById("wnd[0]/usr/ctxtJ_1BNFE_CUST4_1V-VALIDFROM").text = NOVA_DATA_VALIDADE
        session.findById("wnd[0]/usr/ctxtJ_1BNFE_CUST4_1V-VALIDFROM").setFocus
        session.findById("wnd[0]/usr/ctxtJ_1BNFE_CUST4_1V-VALIDFROM").caretPosition = 5
        session.findById("wnd[0]").sendVKey 0

        ' No cenario de 1 modelo, e preciso voltar um nivel antes de salvar
        If cenarioUnico Then
            On Error Resume Next
            session.findById("wnd[0]/tbar[0]/btn[3]").press
            On Error GoTo ErroLinha
        End If

        ' 6) Salvar
        session.findById("wnd[0]/tbar[0]/btn[11]").press

        ' 7) Confirmar popup de solicitacao de transporte, se aparecer
        Dim wndPopup As Object
        On Error Resume Next
        Set wndPopup = Nothing
        Set wndPopup = session.findById("wnd[1]")
        On Error GoTo ErroLinha

        If Not wndPopup Is Nothing Then
            If Len(REQUEST_TRANSPORTE) > 0 Then
                On Error Resume Next
                session.findById("wnd[1]/usr/ctxtDY_LDBID").text = REQUEST_TRANSPORTE
                On Error GoTo ErroLinha
            End If
            wndPopup.findById("tbar[0]/btn[0]").press

            On Error Resume Next
            Set wndPopup = Nothing
            Set wndPopup = session.findById("wnd[1]")
            On Error GoTo ErroLinha

            If Not wndPopup Is Nothing Then
                wndPopup.sendVKey 0
                On Error Resume Next
                Set wndPopup = Nothing
                Set wndPopup = session.findById("wnd[1]")
                On Error GoTo ErroLinha

                If Not wndPopup Is Nothing Then
                    Err.Raise vbObjectError + 1, , "Popup nao fechou apos salvar - registro pode nao ter sido gravado"
                End If
            End If
        End If

        wsData.Cells(i, COL_STATUS).Value = "OK"
        wsData.Cells(i, COL_HORA).Value = Now
        totalOk = totalOk + 1
        Debug.Print "OK: " & bukrs & " / " & branch & " (modelo indice " & k & ")"

ProximaLinha:
        On Error GoTo 0
        ThisWorkbook.Save
    Next i

    MsgBox "Processamento concluido." & vbCrLf & _
           "OK: " & totalOk & vbCrLf & _
           "Erros: " & totalErro & vbCrLf & _
           "Ja estavam prontos (pulados): " & totalPulado, vbInformation
    Exit Sub

ErroLinha:
    wsData.Cells(i, COL_STATUS).Value = "ERRO: " & Err.Description
    wsData.Cells(i, COL_HORA).Value = Now
    totalErro = totalErro + 1
    Debug.Print "Erro na linha " & i & " (" & bukrs & " / " & branch & "): " & Err.Description
    FecharPopupsAbertos session
    Resume ProximaLinha

End Sub

'==============================================================================
' Sub-rotina: TESTE - roda so as linhas de UMA filial (identifica pelo
' Empresa+Filial informados e processa cada modelo dela, na ordem)
'==============================================================================
Sub TesteUmaFilial()

    Dim application As Object
    Dim connection As Object
    Dim session As Object
    Dim SapGuiAuto As Object
    Dim wsData As Worksheet
    Dim lastRow As Long, i As Long

    Dim bukrsTeste As String, branchTeste As String
    bukrsTeste = "CIBR"     ' <-- ajuste para a empresa de teste
    branchTeste = "C069"    ' <-- ajuste para a filial de teste

    Const NOVA_DATA_VALIDADE As String = "01.09.2026"
    Const REQUEST_TRANSPORTE As String = "CD1K9A450X"

    If application Is Nothing Then
        Set SapGuiAuto = GetObject("SAPGUI")
        Set application = SapGuiAuto.GetScriptingEngine
    End If
    If connection Is Nothing Then
        Set connection = application.Children(0)
    End If
    If session Is Nothing Then
        Set session = connection.Children(0)
    End If

    Set wsData = ThisWorkbook.Sheets("Data")
    lastRow = wsData.Cells(wsData.Rows.Count, 1).End(xlUp).Row

    Dim k As Long
    k = 0

    For i = 2 To lastRow
        If Trim(wsData.Cells(i, 1).Value) = bukrsTeste And Trim(wsData.Cells(i, 2).Value) = branchTeste Then

            AbrirTelaFilial session, bukrsTeste

            If Not SelecionarFilial(session, branchTeste) Then
                MsgBox "Filial de teste nao encontrada: " & bukrsTeste & " / " & branchTeste, vbExclamation
                Exit Sub
            End If

            session.findById("wnd[0]/tbar[1]/btn[38]").press
            session.findById("wnd[0]/shellcont/shell").selectItem "04", "Column1"
            session.findById("wnd[0]/shellcont/shell").ensureVisibleHorizontalItem "04", "Column1"
            session.findById("wnd[0]/shellcont/shell").doubleClickItem "04", "Column1"

            Dim tblModelos As Object
            On Error Resume Next
            Set tblModelos = Nothing
            Set tblModelos = session.findById("wnd[0]/usr/tblSAPLJ_1BNFE_CUST02TCTRL_J_1BNFE_CUST4_1V")
            On Error GoTo 0

            Dim cenarioUnico As Boolean
            If tblModelos Is Nothing Then
                cenarioUnico = True
                session.findById("wnd[0]/tbar[1]/btn[6]").press
            Else
                cenarioUnico = False
                Dim posicao As Long
                posicao = 2 * k
                tblModelos.getAbsoluteRow(posicao).Selected = True
                On Error Resume Next
                session.findById("wnd[0]/usr/tblSAPLJ_1BNFE_CUST02TCTRL_J_1BNFE_CUST4_1V/cmbJ_1BNFE_CUST4_1V-MODEL[0," & posicao & "]").setFocus
                On Error GoTo 0
                session.findById("wnd[0]/tbar[1]/btn[6]").press
            End If

            session.findById("wnd[0]/usr/ctxtJ_1BNFE_CUST4_1V-VALIDFROM").text = NOVA_DATA_VALIDADE
            session.findById("wnd[0]/usr/ctxtJ_1BNFE_CUST4_1V-VALIDFROM").setFocus
            session.findById("wnd[0]/usr/ctxtJ_1BNFE_CUST4_1V-VALIDFROM").caretPosition = 5
            session.findById("wnd[0]").sendVKey 0

            If cenarioUnico Then
                On Error Resume Next
                session.findById("wnd[0]/tbar[0]/btn[3]").press
                On Error GoTo 0
            End If

            session.findById("wnd[0]/tbar[0]/btn[11]").press

            Dim wndPopup As Object
            Dim popupFicouAberto As Boolean
            popupFicouAberto = False

            On Error Resume Next
            Set wndPopup = Nothing
            Set wndPopup = session.findById("wnd[1]")
            On Error GoTo 0

            If Not wndPopup Is Nothing Then
                If Len(REQUEST_TRANSPORTE) > 0 Then
                    On Error Resume Next
                    session.findById("wnd[1]/usr/ctxtDY_LDBID").text = REQUEST_TRANSPORTE
                    On Error GoTo 0
                End If
                wndPopup.findById("tbar[0]/btn[0]").press

                On Error Resume Next
                Set wndPopup = Nothing
                Set wndPopup = session.findById("wnd[1]")
                On Error GoTo 0

                If Not wndPopup Is Nothing Then
                    wndPopup.sendVKey 0
                    On Error Resume Next
                    Set wndPopup = Nothing
                    Set wndPopup = session.findById("wnd[1]")
                    On Error GoTo 0
                    If Not wndPopup Is Nothing Then popupFicouAberto = True
                End If
            End If

            If popupFicouAberto Then
                MsgBox "ATENCAO: popup ficou aberto no modelo indice " & k & " - registro pode NAO ter sido gravado.", vbExclamation
                Exit Sub
            End If

            k = k + 1
        End If
    Next i

    If k = 0 Then
        MsgBox "Nenhuma linha encontrada para " & bukrsTeste & " / " & branchTeste, vbExclamation
    Else
        MsgBox "Teste concluido para " & bukrsTeste & " / " & branchTeste & " (" & k & " modelo(s) processado(s)). Confira no SAP.", vbInformation
    End If

End Sub

'==============================================================================
' Sub-rotina: sai e reentra do zero no SPRO, navega e filtra pela empresa
'==============================================================================
Sub AbrirTelaFilial(session As Object, bukrs As String)

    FecharPopupsAbertos session

    session.findById("wnd[0]").maximize
    session.findById("wnd[0]/tbar[0]/okcd").text = "/nspro"
    session.findById("wnd[0]").sendVKey 0

    On Error Resume Next
    session.findById("wnd[1]/usr/btnSPOP-OPTION1").press
    On Error GoTo 0

    session.findById("wnd[0]/tbar[1]/btn[5]").press
    session.findById("wnd[0]/usr/cntlTREE_CONTROL_CONTAINER/shellcont/shell").expandNode "02  1      7"
    session.findById("wnd[0]/usr/cntlTREE_CONTROL_CONTAINER/shellcont/shell").topNode = "01  1      1"
    session.findById("wnd[0]/usr/cntlTREE_CONTROL_CONTAINER/shellcont/shell").expandNode "03  2     18"
    session.findById("wnd[0]/usr/cntlTREE_CONTROL_CONTAINER/shellcont/shell").topNode = "02  1      3"
    session.findById("wnd[0]/usr/cntlTREE_CONTROL_CONTAINER/shellcont/shell").expandNode "04  3      8"
    session.findById("wnd[0]/usr/cntlTREE_CONTROL_CONTAINER/shellcont/shell").topNode = "03  2      6"
    session.findById("wnd[0]/usr/cntlTREE_CONTROL_CONTAINER/shellcont/shell").expandNode "05  4      7"
    session.findById("wnd[0]/usr/cntlTREE_CONTROL_CONTAINER/shellcont/shell").topNode = "03  2      6"
    session.findById("wnd[0]/usr/cntlTREE_CONTROL_CONTAINER/shellcont/shell").selectItem "06  5      1", "2"
    session.findById("wnd[0]/usr/cntlTREE_CONTROL_CONTAINER/shellcont/shell").ensureVisibleHorizontalItem "06  5      1", "2"
    session.findById("wnd[0]/usr/cntlTREE_CONTROL_CONTAINER/shellcont/shell").clickLink "06  5      1", "2"

    ' Popup "Determinar area de trabalho: entrada" - preencher a Empresa e confirmar
    On Error Resume Next
    session.findById("wnd[1]/usr/sub:SAPLSVIX:0100/ctxtD0100_FIELD_TAB-LOWER_LIMIT[0,37]").text = bukrs
    session.findById("wnd[1]/usr/sub:SAPLSVIX:0100/ctxtD0100_FIELD_TAB-LOWER_LIMIT[0,37]").caretPosition = Len(bukrs)
    On Error GoTo 0
    session.findById("wnd[1]/tbar[0]/btn[0]").press

End Sub

'==============================================================================
' Sub-rotina: descarta qualquer popup travado usando Escape (mais seguro
' que .Close, que pode nao ser aceito por todo tipo de janela)
'==============================================================================
Sub FecharPopupsAbertos(session As Object)

    Dim tentativa As Integer
    For tentativa = 1 To 3
        On Error Resume Next
        session.findById("wnd[0]").sendVKey 12
        On Error GoTo 0
    Next tentativa

End Sub

'==============================================================================
' Funcao auxiliar: localiza e seleciona a linha da filial na tabela (ja filtrada por empresa)
'==============================================================================
Function SelecionarFilial(session As Object, branch As String) As Boolean

    Dim tabela As Object
    Dim linhasVisiveis As Integer
    Dim r As Integer
    Dim tentativas As Integer
    Dim valorCelula As String
    Dim btnPosicionar As Object

    Set tabela = session.findById("wnd[0]/usr/tblSAPLJ1BVTCTRL_J_1BBRANCV")
    linhasVisiveis = tabela.RowCount

    ' Tenta usar o botao "Posicionar" para saltar direto ate perto da filial,
    ' em vez de rolar a lista inteira desde o inicio (mais rapido e robusto
    ' para listas grandes, ex: CIBR com muitas filiais)
    On Error Resume Next
    Set btnPosicionar = Nothing
    Set btnPosicionar = session.findById("wnd[0]/usr/btnVIM_POSI_PUSH")
    On Error GoTo 0

    If Not btnPosicionar Is Nothing Then
        btnPosicionar.press
        On Error Resume Next
        session.findById("wnd[1]/usr/sub:SAPLSPO4:0300/ctxtSVALD-VALUE[0,21]").text = branch
        session.findById("wnd[1]/usr/sub:SAPLSPO4:0300/ctxtSVALD-VALUE[0,21]").caretPosition = Len(branch)
        session.findById("wnd[1]").sendVKey 0
        On Error GoTo 0
    Else
        tabela.verticalScrollbar.position = 0
    End If

    ' Escaneia o viewport atual (ja deve estar posicionado perto/no alvo apos
    ' o "Posicionar"); mantido como garantia mesmo se o botao nao existir
    tentativas = 0
    Do While tentativas < 20
        For r = 0 To linhasVisiveis - 1
            On Error Resume Next
            valorCelula = session.findById( _
                "wnd[0]/usr/tblSAPLJ1BVTCTRL_J_1BBRANCV/txtJ_1BBRANCV-BRANCH[0," & r & "]").text
            On Error GoTo 0
            If Trim(valorCelula) = branch Then
                Dim campoBranch As Object
                Set campoBranch = session.findById( _
                    "wnd[0]/usr/tblSAPLJ1BVTCTRL_J_1BBRANCV/txtJ_1BBRANCV-BRANCH[0," & r & "]")
                campoBranch.setFocus
                campoBranch.caretPosition = 0
                On Error Resume Next
                tabela.getAbsoluteRow(tabela.verticalScrollbar.position + r).Selected = True
                On Error GoTo 0
                SelecionarFilial = True
                Exit Function
            End If
        Next r
        tabela.verticalScrollbar.position = tabela.verticalScrollbar.position + linhasVisiveis
        tentativas = tentativas + 1
    Loop

    SelecionarFilial = False

End Function
