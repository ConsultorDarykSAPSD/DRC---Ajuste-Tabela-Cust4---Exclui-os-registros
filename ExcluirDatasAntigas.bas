Attribute VB_Name = "ExcluirDatasAntigas"
'==============================================================================
' Macro: ExcluirDatasAntigas
'
' Exclui os registros ANTIGOS (data 08.05.2026) na visao "Configuracao
' documento fiscal eletronico", DEPOIS que os novos registros (01.09.2026)
' ja foram criados e confirmados como "OK" pela macro de criacao.
'
' Baseado na gravacao: dentro de uma mesma empresa, e possivel processar
' varias filiais SEM salvar entre elas - so precisa selecionar a(s) linha(s)
' antiga(s) de cada filial, clicar "Excluir entrada" (btn[14]) e voltar para
' a lista de filiais. O Salvar acontece so UMA VEZ, ao final de TODA a
' empresa. Depois disso, sai e reentra no SPRO para a proxima empresa.
'
' Posicoes das linhas antigas a excluir numa filial com N modelos:
'    0, 2, 4, ..., 2*(N-1)   (mesma logica de posicionamento da criacao)
'
' SEGURANCA: so processa linhas cuja coluna de Status da CRIACAO (coluna J)
' esteja "OK". Se nao estiver, pula e marca como pulado.
'
' Reaproveita as rotinas AbrirTelaFilial, SelecionarFilial e
' FecharPopupsAbertos ja existentes no modulo AtualizarDatasNFe_v11 - AMBOS
' os modulos precisam estar importados no mesmo arquivo .xlsm.
'
' AJUSTAR ANTES DE RODAR:
'   - REQUEST_TRANSPORTE
'   - Testar com TesteExclusaoUmaFilial primeiro
'==============================================================================

Sub ExcluirDatasAntigas()

    Dim application As Object
    Dim connection As Object
    Dim session As Object
    Dim SapGuiAuto As Object

    Dim wsData As Worksheet
    Dim lastRow As Long, i As Long
    Dim bukrs As String, branch As String, chave As String

    Const REQUEST_TRANSPORTE As String = "CD1K9A450X"
    Const COL_STATUS_CRIACAO As Long = 10   ' coluna J (status da criacao)
    Const COL_STATUS_EXCL As Long = 13      ' coluna M
    Const COL_HORA_EXCL As Long = 14        ' coluna N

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

    If Trim(wsData.Cells(1, COL_STATUS_EXCL).Value) = "" Then wsData.Cells(1, COL_STATUS_EXCL).Value = "Status Exclusao"
    If Trim(wsData.Cells(1, COL_HORA_EXCL).Value) = "" Then wsData.Cells(1, COL_HORA_EXCL).Value = "Hora Exclusao"

    ' Agrupar por Empresa -> Filial, mantendo ordem de primeira ocorrencia
    Dim empresas As Collection
    Set empresas = New Collection
    Dim gruposPorEmpresa As Object
    Set gruposPorEmpresa = CreateObject("Scripting.Dictionary")   ' bukrs -> Dictionary(branch -> Collection de linhas)

    For i = 2 To lastRow
        bukrs = Trim(wsData.Cells(i, 1).Value)
        branch = Trim(wsData.Cells(i, 2).Value)

        If Not gruposPorEmpresa.Exists(bukrs) Then
            gruposPorEmpresa.Add bukrs, CreateObject("Scripting.Dictionary")
            empresas.Add bukrs
        End If

        Dim gruposFiliais As Object
        Set gruposFiliais = gruposPorEmpresa(bukrs)
        If Not gruposFiliais.Exists(branch) Then
            gruposFiliais.Add branch, New Collection
        End If
        gruposFiliais(branch).Add i
    Next i

    Dim totalOk As Long, totalErro As Long, totalPulado As Long
    totalOk = 0
    totalErro = 0
    totalPulado = 0

    Dim emp As Variant
    For Each emp In empresas

        bukrs = CStr(emp)

        On Error GoTo ErroEmpresa
        AbrirTelaFilial session, bukrs

        Dim gruposFiliaisEmpresa As Object
        Set gruposFiliaisEmpresa = gruposPorEmpresa(bukrs)

        Dim brc As Variant
        For Each brc In gruposFiliaisEmpresa.Keys

            branch = CStr(brc)
            Dim linhasGrupo As Collection
            Set linhasGrupo = gruposFiliaisEmpresa(brc)

            ' So processa se TODAS as linhas do grupo ja estao "OK" na criacao
            Dim criacaoConfirmada As Boolean
            criacaoConfirmada = True
            Dim ln As Variant
            For Each ln In linhasGrupo
                If UCase(Trim(wsData.Cells(ln, COL_STATUS_CRIACAO).Value)) <> "OK" Then
                    criacaoConfirmada = False
                    Exit For
                End If
            Next ln

            ' Pula se algum registro do grupo ja foi excluido antes
            Dim jaExcluido As Boolean
            jaExcluido = True
            For Each ln In linhasGrupo
                If UCase(Trim(wsData.Cells(ln, COL_STATUS_EXCL).Value)) <> "OK" Then
                    jaExcluido = False
                    Exit For
                End If
            Next ln

            If Not criacaoConfirmada Then
                MarcarGrupoExclusao wsData, linhasGrupo, COL_STATUS_EXCL, COL_HORA_EXCL, "PULADO: criacao nao confirmada como OK"
                totalPulado = totalPulado + linhasGrupo.Count
                GoTo ProximaFilialExclusao
            End If

            If jaExcluido Then
                totalPulado = totalPulado + linhasGrupo.Count
                GoTo ProximaFilialExclusao
            End If

            On Error GoTo ErroFilialExclusao

            If Not SelecionarFilial(session, branch) Then
                MarcarGrupoExclusao wsData, linhasGrupo, COL_STATUS_EXCL, COL_HORA_EXCL, "ERRO: filial nao encontrada na tela"
                totalErro = totalErro + linhasGrupo.Count
                GoTo ProximaFilialExclusao
            End If

            session.findById("wnd[0]/tbar[1]/btn[38]").press
            session.findById("wnd[0]/shellcont/shell").selectItem "04", "Column1"
            session.findById("wnd[0]/shellcont/shell").ensureVisibleHorizontalItem "04", "Column1"
            session.findById("wnd[0]/shellcont/shell").doubleClickItem "04", "Column1"

            Dim tblModelos As Object
            Set tblModelos = session.findById("wnd[0]/usr/tblSAPLJ_1BNFE_CUST02TCTRL_J_1BNFE_CUST4_1V")

            ' Selecionar todas as linhas ANTIGAS (posicoes 0, 2, 4, ...) de uma vez
            Dim k As Long, ultimaPosicao As Long
            For k = 0 To linhasGrupo.Count - 1
                ultimaPosicao = 2 * k
                tblModelos.getAbsoluteRow(ultimaPosicao).Selected = True
            Next k

            On Error Resume Next
            session.findById("wnd[0]/usr/tblSAPLJ_1BNFE_CUST02TCTRL_J_1BNFE_CUST4_1V/cmbJ_1BNFE_CUST4_1V-MODEL[0," & ultimaPosicao & "]").setFocus
            On Error GoTo ErroFilialExclusao

            session.findById("wnd[0]/tbar[1]/btn[14]").press   ' Excluir entrada

            ' Voltar para a lista de filiais (sem salvar ainda)
            VoltarParaListaFiliais session

            MarcarGrupoExclusao wsData, linhasGrupo, COL_STATUS_EXCL, COL_HORA_EXCL, "OK"
            totalOk = totalOk + linhasGrupo.Count
            Debug.Print "Excluido: " & bukrs & " / " & branch

ProximaFilialExclusao:
            On Error GoTo ErroEmpresa
        Next brc

        ' Salvar UMA VEZ ao final de toda a empresa
        session.findById("wnd[0]/tbar[0]/btn[11]").press

        Dim wndPopup As Object
        On Error Resume Next
        Set wndPopup = Nothing
        Set wndPopup = session.findById("wnd[1]")
        On Error GoTo ErroEmpresa

        If Not wndPopup Is Nothing Then
            If Len(REQUEST_TRANSPORTE) > 0 Then
                On Error Resume Next
                session.findById("wnd[1]/usr/ctxtDY_LDBID").text = REQUEST_TRANSPORTE
                On Error GoTo ErroEmpresa
            End If
            wndPopup.findById("tbar[0]/btn[0]").press

            On Error Resume Next
            Set wndPopup = Nothing
            Set wndPopup = session.findById("wnd[1]")
            On Error GoTo ErroEmpresa

            If Not wndPopup Is Nothing Then
                wndPopup.sendVKey 0
            End If
        End If

        ThisWorkbook.Save

ProximaEmpresa:
        On Error GoTo 0
    Next emp

    MsgBox "Exclusao concluida." & vbCrLf & _
           "OK: " & totalOk & vbCrLf & _
           "Erros: " & totalErro & vbCrLf & _
           "Pulados: " & totalPulado, vbInformation
    Exit Sub

ErroFilialExclusao:
    MarcarGrupoExclusao wsData, linhasGrupo, COL_STATUS_EXCL, COL_HORA_EXCL, "ERRO: " & Err.Description
    totalErro = totalErro + linhasGrupo.Count
    Debug.Print "Erro excluindo " & bukrs & " / " & branch & ": " & Err.Description
    FecharPopupsAbertos session
    Resume ProximaFilialExclusao

ErroEmpresa:
    Debug.Print "Erro na empresa " & bukrs & ": " & Err.Description
    FecharPopupsAbertos session
    ThisWorkbook.Save
    Resume ProximaEmpresa

End Sub

'==============================================================================
' Sub-rotina: TESTE - exclui os registros antigos de UMA filial (sem salvar
' as outras, salva so essa)
'==============================================================================
Sub TesteExclusaoUmaFilial()

    Dim application As Object
    Dim connection As Object
    Dim session As Object
    Dim SapGuiAuto As Object
    Dim wsData As Worksheet
    Dim lastRow As Long, i As Long

    Dim bukrsTeste As String, branchTeste As String
    bukrsTeste = "CIBR"     ' <-- ajuste para a empresa de teste
    branchTeste = "C002"    ' <-- ajuste para a filial de teste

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

    Dim countModelos As Long
    countModelos = 0
    For i = 2 To lastRow
        If Trim(wsData.Cells(i, 1).Value) = bukrsTeste And Trim(wsData.Cells(i, 2).Value) = branchTeste Then
            countModelos = countModelos + 1
        End If
    Next i
    If countModelos = 0 Then countModelos = 1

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
    Set tblModelos = session.findById("wnd[0]/usr/tblSAPLJ_1BNFE_CUST02TCTRL_J_1BNFE_CUST4_1V")

    Dim k As Long, ultimaPosicao As Long
    For k = 0 To countModelos - 1
        ultimaPosicao = 2 * k
        tblModelos.getAbsoluteRow(ultimaPosicao).Selected = True
    Next k

    On Error Resume Next
    session.findById("wnd[0]/usr/tblSAPLJ_1BNFE_CUST02TCTRL_J_1BNFE_CUST4_1V/cmbJ_1BNFE_CUST4_1V-MODEL[0," & ultimaPosicao & "]").setFocus
    On Error GoTo 0

    session.findById("wnd[0]/tbar[1]/btn[14]").press

    VoltarParaListaFiliais session

    session.findById("wnd[0]/tbar[0]/btn[11]").press

    Dim wndPopup As Object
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
        If Not wndPopup Is Nothing Then wndPopup.sendVKey 0
    End If

    MsgBox "Teste de exclusao concluido para " & bukrsTeste & " / " & branchTeste & " (" & countModelos & " modelo(s)). Confira no SAP.", vbInformation

End Sub

'==============================================================================
' Sub-rotina auxiliar: grava o mesmo status/hora de exclusao em todas as
' linhas de um grupo
'==============================================================================
Sub MarcarGrupoExclusao(wsData As Worksheet, linhasGrupo As Collection, colStatus As Long, colHora As Long, status As String)
    Dim ln As Variant
    For Each ln In linhasGrupo
        wsData.Cells(ln, colStatus).Value = status
        wsData.Cells(ln, colHora).Value = Now
    Next ln
End Sub

'==============================================================================
' Sub-rotina auxiliar: pressiona Voltar repetidamente ate a lista de filiais
' reaparecer (evita depender de contar exatamente quantos Back sao precisos)
'==============================================================================
Sub VoltarParaListaFiliais(session As Object)

    Dim tentativas As Integer
    Dim tabela As Object

    tentativas = 0
    Do While tentativas < 6
        On Error Resume Next
        Set tabela = Nothing
        Set tabela = session.findById("wnd[0]/usr/tblSAPLJ1BVTCTRL_J_1BBRANCV")
        On Error GoTo 0

        If Not tabela Is Nothing Then Exit Sub

        On Error Resume Next
        session.findById("wnd[0]/tbar[0]/btn[3]").press
        On Error GoTo 0

        tentativas = tentativas + 1
    Loop

End Sub
