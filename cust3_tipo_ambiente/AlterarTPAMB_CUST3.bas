Attribute VB_Name = "AlterarTPAMB_CUST3"
'==============================================================================
' Modulo: AlterarTPAMB_CUST3
'
' Altera o campo TIPO DE AMBIENTE (TPAMB) da J_1BNFE_CUST3 (visao
' J_1BNFE_CUST3_1V - Configuracao do sistema / conexoes) via SAP GUI Scripting.
'
'   2 = Homologacao / Qualidade      1 = Producao
'
' O valor desejado e escolhido na aba "Painel" (celula C6).
' Na aba "Data", coluna F ("Alterar?"), S = altera / N = nao mexe na linha.
' Status por linha: aba "Data" colunas G..J. Historico: aba "Log".
'
' Dois modos de navegacao (Painel C8):
'   SPRO : mesmo caminho do SPRO usado na CUST4 (empresa -> filial -> estrutura
'          de dialogo -> no da CUST3). Grava 1 vez por filial.
'   SM30 : abre a visao (Painel C9) direto na SM30 com todos os registros.
'          Grava 1 vez no final.
'
' Seguranca:
'   - A macro LE na grade empresa/filial/modelo/valido desde de cada linha e so
'     altera a linha que bater com a aba Data. Nao cria e nao exclui registros.
'   - Se o SAP ja estiver com o valor desejado, so marca "OK (ja estava X)".
'   - Depois de gravar, LE de novo a grade e so marca OK se o valor ficou certo.
'   - Linhas ja OK para o mesmo valor sao puladas: pode clicar START de novo.
'   - Botao "Diagnostico" so le as telas e escreve no Log, sem alterar nada.
'==============================================================================
Option Explicit

Private Const SH_PAINEL As String = "Painel"
Private Const SH_DATA As String = "Data"
Private Const SH_LOG As String = "Log"
Private Const TITULO As String = "Alterar Tipo de Ambiente CUST3"

' Colunas da aba Data
Private Const COL_EMP As Long = 1        ' A
Private Const COL_FIL As Long = 2        ' B
Private Const COL_MOD As Long = 3        ' C
Private Const COL_DAT As Long = 4        ' D  Valido desde
Private Const COL_TPEXP As Long = 5      ' E  Tipo ambiente (export)
Private Const COL_ALTERAR As Long = 6    ' F  Alterar? S/N
Private Const COL_ST As Long = 7         ' G  Status
Private Const COL_HR As Long = 8         ' H  Data/hora
Private Const COL_ANTES As Long = 9      ' I  Valor encontrado no SAP antes
Private Const COL_ALVO As Long = 10      ' J  Valor gravado (alvo)

' Celulas de parametro na aba Painel
Private Const CEL_ALVO As String = "C6"
Private Const CEL_REQUEST As String = "C7"
Private Const CEL_MODO As String = "C8"
Private Const CEL_VISAO As String = "C9"
Private Const CEL_NO As String = "C10"

Private Const TBL_FILIAIS As String = "wnd[0]/usr/tblSAPLJ1BVTCTRL_J_1BBRANCV"
Private Const TREE_ESTRUTURA As String = "wnd[0]/shellcont/shell"

Private gSession As Object
Private gAlvo As String
Private gRequest As String
Private gModo As String
Private gVisao As String
Private gNo As String

'==============================================================================
' BOTAO START
'==============================================================================
Public Sub Iniciar()

    If Not CarregarParametros() Then Exit Sub

    Dim pend As Long
    pend = ContarPendentes("", "", "")
    If pend = 0 Then
        MsgBox "Nenhuma linha pendente para o valor " & gAlvo & "." & vbCrLf & _
               "(Linhas com Alterar = N ou ja OK com esse valor sao puladas.)", vbInformation, TITULO
        Exit Sub
    End If

    If MsgBox("Alterar o TIPO DE AMBIENTE da J_1BNFE_CUST3?" & vbCrLf & vbCrLf & _
              "Novo valor: " & gAlvo & " - " & DescricaoAlvo(gAlvo) & vbCrLf & _
              "Linhas a processar: " & pend & vbCrLf & _
              "Modo: " & gModo & IIf(gModo = "SM30", " (visao " & gVisao & ")", "") & vbCrLf & _
              "Request: " & IIf(gRequest = "", "(nenhuma)", gRequest) & vbCrLf & vbCrLf & _
              "Deixe o SAP logado no ambiente/mandante correto e nao mexa nele durante a execucao.", _
              vbQuestion + vbYesNo + vbDefaultButton2, TITULO) <> vbYes Then Exit Sub

    If Not ConectarSAP() Then Exit Sub

    Dim t0 As Date
    t0 = Now
    RegistrarLog "START", "", "", "", 0, "Inicio. Alvo=" & gAlvo & " Modo=" & gModo & " Request=" & gRequest

    Executar "", "", ""

    Application.StatusBar = False
    Dim falta As Long
    falta = ContarPendentes("", "", "")
    RegistrarLog "START", "", "", "", 0, "Fim. Pendentes: " & falta & ". Duracao: " & Format(Now - t0, "hh:mm:ss")
    ThisWorkbook.Save

    MsgBox "Processamento concluido em " & Format(Now - t0, "hh:mm:ss") & "." & vbCrLf & vbCrLf & _
           "Linhas processadas: " & pend & vbCrLf & _
           "Pendentes / com erro: " & falta & vbCrLf & vbCrLf & _
           IIf(falta > 0, "Veja a coluna G da aba Data e a aba Log, corrija e clique START de novo (linhas OK sao puladas).", _
               "Todas as linhas estao com Tipo de ambiente = " & gAlvo & "."), _
           IIf(falta > 0, vbExclamation, vbInformation), TITULO

End Sub

'==============================================================================
' Botoes auxiliares
'==============================================================================
Public Sub TesteUmRegistro()

    If Not CarregarParametros() Then Exit Sub

    Dim emp As String, fil As String, modelo As String
    emp = UCase(Trim(InputBox("Empresa do registro de teste (ex.: CBSI):", "Teste 1 registro")))
    If emp = "" Then Exit Sub
    fil = UCase(Trim(InputBox("Local de negocios (filial) do teste (ex.: 7701):", "Teste 1 registro")))
    If fil = "" Then Exit Sub
    modelo = Trim(InputBox("Modelo da nota (ex.: 55):", "Teste 1 registro", "55"))
    If modelo = "" Then Exit Sub

    If ContarPendentes(emp, fil, modelo) = 0 Then
        MsgBox "Nenhuma linha pendente na aba Data para " & emp & " / " & fil & " / modelo " & modelo & "." & vbCrLf & _
               "(Confira se existe, se Alterar = S e se ja nao esta OK com o valor " & gAlvo & ".)", vbExclamation, "Teste 1 registro"
        Exit Sub
    End If

    If MsgBox("Alterar SO o registro " & emp & " / " & fil & " / modelo " & modelo & _
              " para Tipo de ambiente " & gAlvo & " - " & DescricaoAlvo(gAlvo) & "?", _
              vbQuestion + vbYesNo, "Teste 1 registro") <> vbYes Then Exit Sub

    If Not ConectarSAP() Then Exit Sub

    RegistrarLog "TESTE", emp, fil, modelo, 0, "Teste 1 registro. Alvo=" & gAlvo & " Modo=" & gModo
    Executar emp, fil, modelo
    Application.StatusBar = False
    ThisWorkbook.Save

    MsgBox "Teste concluido. Pendentes nesse registro: " & ContarPendentes(emp, fil, modelo) & "." & vbCrLf & _
           "Veja a coluna G da aba Data e confira no SAP.", vbInformation, "Teste 1 registro"

End Sub

' So le as telas e escreve no Log (nos da estrutura de dialogo, colunas da grade).
' Nao altera e nao grava nada.
Public Sub Diagnostico()

    If Not CarregarParametrosBasicos() Then Exit Sub
    If Not ConectarSAP() Then Exit Sub

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SH_DATA)
    Dim emp As String, fil As String

    On Error GoTo Falha

    If gModo = "SPRO" Then
        emp = Trim(CStr(ws.Cells(2, COL_EMP).Value))
        fil = Trim(CStr(ws.Cells(2, COL_FIL).Value))
        RegistrarLog "DIAG", emp, fil, "", 0, "Diagnostico modo SPRO (1a linha da aba Data)"
        AbrirTelaFilial emp
        If Not SelecionarFilial(fil) Then Err.Raise vbObjectError + 701, , "filial " & fil & " nao encontrada"
        gSession.findById("wnd[0]/tbar[1]/btn[38]").press
        RegistrarLog "DIAG", emp, fil, "", 0, "Nos da estrutura de dialogo: " & ListarNos()
        EntrarNoCust3
        RegistrarLog "DIAG", emp, fil, "", 0, "Tela apos entrar no no: " & DescreverTela()
    Else
        RegistrarLog "DIAG", "", "", "", 0, "Diagnostico modo SM30 (visao " & gVisao & ")"
        AbrirSM30
        RegistrarLog "DIAG", "", "", "", 0, "Tela da visao: " & DescreverTela()
    End If

    FecharPopupsAbertos
    Application.StatusBar = False
    ThisWorkbook.Save
    MsgBox "Diagnostico gravado na aba Log. Nada foi alterado no SAP.", vbInformation, TITULO
    Exit Sub

Falha:
    RegistrarLog "DIAG", emp, fil, "", 0, "ERRO: " & Err.Description & " | Tela: " & DescreverTela()
    FecharPopupsAbertos
    ThisWorkbook.Save
    MsgBox "Diagnostico parou com erro (gravado na aba Log): " & Err.Description, vbExclamation, TITULO

End Sub

Public Sub LimparStatus()
    If MsgBox("Limpar os status (colunas G a J) da aba Data?", vbQuestion + vbYesNo + vbDefaultButton2, TITULO) <> vbYes Then Exit Sub
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SH_DATA)
    Dim lastRow As Long
    lastRow = UltimaLinha(ws)
    If lastRow >= 2 Then ws.Range(ws.Cells(2, COL_ST), ws.Cells(lastRow, COL_ALVO)).ClearContents
    RegistrarLog "LIMPAR", "", "", "", 0, "Status limpos pelo usuario"
End Sub

'==============================================================================
' Execucao
'==============================================================================
Private Sub Executar(fEmp As String, fFil As String, fMod As String)
    If gModo = "SM30" Then
        ExecutarSM30 fEmp, fFil, fMod
    Else
        ExecutarSPRO fEmp, fFil, fMod
    End If
End Sub

' ---------- Modo SPRO: empresa -> filial -> no da CUST3 (grava por filial) ----------
Private Sub ExecutarSPRO(fEmp As String, fFil As String, fMod As String)

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SH_DATA)

    Dim grupos As Object                 ' emp -> Dictionary(fil -> Dictionary(chave -> linha))
    Set grupos = CreateObject("Scripting.Dictionary")
    Dim empresas As New Collection
    Dim i As Long, emp As String, fil As String

    For i = 2 To UltimaLinha(ws)
        If LinhaPendente(ws, i, fEmp, fFil, fMod) Then
            emp = UCase(Trim(CStr(ws.Cells(i, COL_EMP).Value)))
            fil = UCase(Trim(CStr(ws.Cells(i, COL_FIL).Value)))
            If Not grupos.Exists(emp) Then
                grupos.Add emp, CreateObject("Scripting.Dictionary")
                empresas.Add emp
            End If
            If Not grupos(emp).Exists(fil) Then grupos(emp).Add fil, CreateObject("Scripting.Dictionary")
            grupos(emp)(fil)(ChaveLinha(ws, i)) = i
        End If
    Next i

    Dim vEmp As Variant, vFil As Variant
    Dim alvos As Object
    Dim telaAberta As Boolean
    Dim nEmp As Long, nFil As Long, msgErro As String

    For Each vEmp In empresas
        emp = CStr(vEmp)
        nEmp = nEmp + 1
        telaAberta = False
        nFil = 0

        For Each vFil In grupos(emp).Keys
            fil = CStr(vFil)
            nFil = nFil + 1
            Set alvos = grupos(emp)(fil)
            Application.StatusBar = "Empresa " & emp & " (" & nEmp & "/" & empresas.Count & ") - filial " & fil & _
                                    " (" & nFil & "/" & grupos(emp).Count & ")"

            On Error GoTo ErroFilial
            If Not telaAberta Then
                AbrirTelaFilial emp
                telaAberta = True
            End If
            ProcessarFilialSPRO ws, emp, fil, alvos
            On Error GoTo 0
            ThisWorkbook.Save
ProximaFilial:
            On Error GoTo 0
            DoEvents
        Next vFil
    Next vEmp

    Exit Sub

ErroFilial:
    msgErro = Err.Description
    MarcarRestantes ws, alvos, "ERRO: " & msgErro
    RegistrarLog "ALTERAR", emp, fil, "", 0, "ERRO: " & msgErro
    FecharPopupsAbertos
    telaAberta = False                   ' reabre o SPRO do zero na proxima filial
    ThisWorkbook.Save
    Resume ProximaFilial

End Sub

Private Sub ProcessarFilialSPRO(ws As Worksheet, emp As String, fil As String, alvos As Object)

    If Not SelecionarFilial(fil) Then
        Err.Raise vbObjectError + 101, , "filial " & fil & " nao encontrada na tela da empresa " & emp
    End If

    gSession.findById("wnd[0]/tbar[1]/btn[38]").press
    EntrarNoCust3

    Dim alterados As Collection
    Dim tblId As String
    tblId = AcharTabelaTPAMB()

    If tblId = "" Then
        Set alterados = ProcessarDetalhe(ws, emp, fil, alvos)
    Else
        Set alterados = ProcessarGrade(ws, tblId, emp, fil, alvos)
    End If

    If alterados.Count > 0 Then
        GravarEConferir ws, alterados, tblId, emp, fil
    End If

    MarcarRestantes ws, alvos, "ERRO: registro (modelo/valido desde) nao encontrado no SAP para esta filial"
    VoltarParaListaFiliais

End Sub

' ---------- Modo SM30: tudo numa grade so (grava 1 vez) ----------
Private Sub ExecutarSM30(fEmp As String, fFil As String, fMod As String)

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SH_DATA)
    Dim alvos As Object
    Set alvos = CreateObject("Scripting.Dictionary")
    Dim i As Long

    For i = 2 To UltimaLinha(ws)
        If LinhaPendente(ws, i, fEmp, fFil, fMod) Then alvos(ChaveLinha(ws, i)) = i
    Next i
    If alvos.Count = 0 Then Exit Sub

    Dim alterados As Collection
    Dim tblId As String, msgErro As String

    On Error GoTo Erro
    AbrirSM30
    tblId = AcharTabelaTPAMB()
    If tblId = "" Then Err.Raise vbObjectError + 801, , "nao achei a grade com a coluna TPAMB na visao " & gVisao
    Set alterados = ProcessarGrade(ws, tblId, "", "", alvos)
    If alterados.Count > 0 Then GravarEConferir ws, alterados, tblId, "", ""
    MarcarRestantes ws, alvos, "ERRO: registro nao encontrado na visao " & gVisao
    On Error GoTo 0
    FecharPopupsAbertos
    ThisWorkbook.Save
    Exit Sub

Erro:
    msgErro = Err.Description
    MarcarRestantes ws, alvos, "ERRO: " & msgErro
    If Not alterados Is Nothing Then
        Dim v As Variant
        For Each v In alterados
            If Left(CStr(ws.Cells(CLng(v), COL_ST).Value), 2) <> "OK" Then
                MarcarLinha ws, CLng(v), "VERIFICAR: alteracao pode nao ter sido gravada - " & msgErro
            End If
        Next v
    End If
    RegistrarLog "ALTERAR", "", "", "", 0, "ERRO SM30: " & msgErro
    FecharPopupsAbertos
    ThisWorkbook.Save

End Sub

'==============================================================================
' Grade: le cada linha, compara com a aba Data e altera o TPAMB
' alvos: Dictionary(chave -> linha Excel). Linhas tratadas saem do dicionario.
' Retorna a colecao de linhas Excel alteradas (falta gravar).
'==============================================================================
Private Function ProcessarGrade(ws As Worksheet, tblId As String, ctxEmp As String, ctxFil As String, alvos As Object) As Collection

    Dim alterados As New Collection
    Dim tbl As Object
    Dim cEmp As Long, cFil As Long, cMod As Long, cDat As Long, cTp As Long
    Dim total As Long, visiveis As Long, inicio As Long, pos As Long, r As Long, a As Long
    Dim vEmp As String, vFil As String, vMod As String, vDat As String, vTp As String
    Dim chave As String, ln As Long
    Dim mudouPagina As Boolean

    Set tbl = gSession.findById(tblId)
    MapearColunas tbl, cEmp, cFil, cMod, cDat, cTp
    If cMod < 0 Or cDat < 0 Or cTp < 0 Then Err.Raise vbObjectError + 901, , "nao achei as colunas MODEL/VALIDFROM/TPAMB na grade"
    If (cEmp < 0 And ctxEmp = "") Or (cFil < 0 And ctxFil = "") Then Err.Raise vbObjectError + 902, , "a grade nao tem as colunas BUKRS/BRANCH"

    tbl.verticalScrollbar.Position = 0
    Set tbl = gSession.findById(tblId)
    total = tbl.RowCount
    visiveis = tbl.VisibleRowCount
    If visiveis <= 0 Then visiveis = 1

    inicio = 0
    Do While inicio < total And alvos.Count > 0
        If inicio > 0 Then
            tbl.verticalScrollbar.Position = inicio
            ChecarErroSAP "ao rolar a grade"
        End If
        Set tbl = gSession.findById(tblId)
        pos = tbl.verticalScrollbar.Position
        mudouPagina = False

        For r = 0 To visiveis - 1
            a = pos + r
            If a >= total Then Exit For
            vMod = SoDigitos(LerCelula(tbl.GetCell(r, cMod)))
            If vMod <> "" Then
                vDat = SoDigitos(CStr(tbl.GetCell(r, cDat).Text))
                If cEmp >= 0 Then vEmp = UCase(LerCelula(tbl.GetCell(r, cEmp))) Else vEmp = ctxEmp
                If cFil >= 0 Then vFil = UCase(LerCelula(tbl.GetCell(r, cFil))) Else vFil = ctxFil
                chave = MontarChave(vEmp, vFil, vMod, vDat)
                If alvos.Exists(chave) Then
                    ln = alvos(chave)
                    alvos.Remove chave
                    vTp = LerTPAMB(tbl.GetCell(r, cTp))
                    If Trim(CStr(ws.Cells(ln, COL_ANTES).Value)) = "" Then ws.Cells(ln, COL_ANTES).Value = "'" & vTp
                    If vTp = gAlvo Then
                        MarcarLinha ws, ln, "OK (ja estava " & gAlvo & ")"
                        ws.Cells(ln, COL_ALVO).Value = "'" & gAlvo
                        RegistrarLog "ALTERAR", vEmp, vFil, vMod, ln, "Ja estava " & gAlvo
                    Else
                        GravarTPAMB tbl.GetCell(r, cTp), gAlvo
                        MarcarLinha ws, ln, "ALTERADO " & vTp & " -> " & gAlvo & " - aguardando gravar"
                        ws.Cells(ln, COL_ALVO).Value = "'" & gAlvo
                        alterados.Add ln
                        mudouPagina = True
                    End If
                End If
            End If
        Next r

        If mudouPagina Then
            gSession.findById("wnd[0]").sendVKey 0
            ChecarErroSAP "apos alterar o tipo de ambiente"
        End If
        Set tbl = gSession.findById(tblId)
        inicio = pos + visiveis
    Loop

    Set ProcessarGrade = alterados

End Function

' Filial com um unico registro: o SAP pode abrir direto a tela de detalhe
Private Function ProcessarDetalhe(ws As Worksheet, emp As String, fil As String, alvos As Object) As Collection

    Dim alterados As New Collection
    Dim fTp As Object, fMod As Object, fDat As Object
    Dim vMod As String, vDat As String, vTp As String, chave As String, ln As Long

    Set fTp = AcharCampo(gSession.findById("wnd[0]/usr"), "-TPAMB")
    Set fMod = AcharCampo(gSession.findById("wnd[0]/usr"), "-MODEL")
    Set fDat = AcharCampo(gSession.findById("wnd[0]/usr"), "-VALIDFROM")
    If fTp Is Nothing Or fMod Is Nothing Or fDat Is Nothing Then
        Err.Raise vbObjectError + 1001, , "nao achei grade nem campos TPAMB/MODEL/VALIDFROM na tela (rode o Diagnostico)"
    End If

    vMod = SoDigitos(LerCelula(fMod))
    vDat = SoDigitos(CStr(fDat.Text))
    chave = MontarChave(emp, fil, vMod, vDat)
    If alvos.Exists(chave) Then
        ln = alvos(chave)
        alvos.Remove chave
        vTp = LerTPAMB(fTp)
        If Trim(CStr(ws.Cells(ln, COL_ANTES).Value)) = "" Then ws.Cells(ln, COL_ANTES).Value = "'" & vTp
        ws.Cells(ln, COL_ALVO).Value = "'" & gAlvo
        If vTp = gAlvo Then
            MarcarLinha ws, ln, "OK (ja estava " & gAlvo & ")"
            RegistrarLog "ALTERAR", emp, fil, vMod, ln, "Ja estava " & gAlvo
        Else
            GravarTPAMB fTp, gAlvo
            gSession.findById("wnd[0]").sendVKey 0
            ChecarErroSAP "apos alterar o tipo de ambiente"
            MarcarLinha ws, ln, "ALTERADO " & vTp & " -> " & gAlvo & " - aguardando gravar"
            alterados.Add ln
        End If
    End If

    Set ProcessarDetalhe = alterados

End Function

' Salva (com request) e confere lendo de novo o SAP
Private Sub GravarEConferir(ws As Worksheet, alterados As Collection, tblId As String, ctxEmp As String, ctxFil As String)

    Dim v As Variant
    session_press "wnd[0]/tbar[0]/btn[11]"
    TratarPopupRequest
    ChecarErroSAP "ao salvar"

    Dim conferir As Object
    Set conferir = CreateObject("Scripting.Dictionary")
    For Each v In alterados
        MarcarLinha ws, CLng(v), "GRAVADO - conferindo"
        conferir(ChaveLinha(ws, CLng(v))) = CLng(v)
    Next v

    Dim tbl As Object, f As Object
    Dim cEmp As Long, cFil As Long, cMod As Long, cDat As Long, cTp As Long
    Dim total As Long, visiveis As Long, inicio As Long, pos As Long, r As Long
    Dim vEmp As String, vFil As String, vMod As String, vDat As String, vTp As String
    Dim chave As String, ln As Long

    If tblId = "" Then
        ' tela de detalhe
        Set f = AcharCampo(gSession.findById("wnd[0]/usr"), "-TPAMB")
        If Not f Is Nothing Then
            vTp = LerTPAMB(f)
            For Each v In alterados
                ConferirLinha ws, CLng(v), vTp
            Next v
            conferir.RemoveAll
        End If
    Else
        Set tbl = Nothing
        On Error Resume Next
        Set tbl = gSession.findById(tblId)
        On Error GoTo 0
        If Not tbl Is Nothing Then
            MapearColunas tbl, cEmp, cFil, cMod, cDat, cTp
            tbl.verticalScrollbar.Position = 0
            Set tbl = gSession.findById(tblId)
            total = tbl.RowCount
            visiveis = tbl.VisibleRowCount
            If visiveis <= 0 Then visiveis = 1
            inicio = 0
            Do While inicio < total And conferir.Count > 0
                If inicio > 0 Then tbl.verticalScrollbar.Position = inicio
                Set tbl = gSession.findById(tblId)
                pos = tbl.verticalScrollbar.Position
                For r = 0 To visiveis - 1
                    If pos + r >= total Then Exit For
                    vMod = SoDigitos(LerCelula(tbl.GetCell(r, cMod)))
                    If vMod <> "" Then
                        vDat = SoDigitos(CStr(tbl.GetCell(r, cDat).Text))
                        If cEmp >= 0 Then vEmp = UCase(LerCelula(tbl.GetCell(r, cEmp))) Else vEmp = ctxEmp
                        If cFil >= 0 Then vFil = UCase(LerCelula(tbl.GetCell(r, cFil))) Else vFil = ctxFil
                        chave = MontarChave(vEmp, vFil, vMod, vDat)
                        If conferir.Exists(chave) Then
                            ln = conferir(chave)
                            conferir.Remove chave
                            ConferirLinha ws, ln, LerTPAMB(tbl.GetCell(r, cTp))
                        End If
                    End If
                Next r
                inicio = pos + visiveis
            Loop
        End If
    End If

    For Each v In conferir.Keys
        ln = conferir(v)
        MarcarLinha ws, ln, "VERIFICAR: gravado, mas nao consegui reler o valor - confira no SAP"
        RegistrarLog "CONFERIR", CStr(ws.Cells(ln, COL_EMP).Value), CStr(ws.Cells(ln, COL_FIL).Value), CStr(ws.Cells(ln, COL_MOD).Value), ln, "Nao consegui reler apos gravar"
    Next v

End Sub

Private Sub ConferirLinha(ws As Worksheet, ln As Long, valorSAP As String)
    If valorSAP = gAlvo Then
        MarcarLinha ws, ln, "OK"
        RegistrarLog "ALTERAR", CStr(ws.Cells(ln, COL_EMP).Value), CStr(ws.Cells(ln, COL_FIL).Value), CStr(ws.Cells(ln, COL_MOD).Value), ln, _
                     "Alterado " & CStr(ws.Cells(ln, COL_ANTES).Value) & " -> " & gAlvo & " e gravado"
    Else
        MarcarLinha ws, ln, "ERRO: apos gravar o SAP mostra '" & valorSAP & "' (esperado " & gAlvo & ")"
        RegistrarLog "ALTERAR", CStr(ws.Cells(ln, COL_EMP).Value), CStr(ws.Cells(ln, COL_FIL).Value), CStr(ws.Cells(ln, COL_MOD).Value), ln, _
                     "ERRO na conferencia: SAP mostra '" & valorSAP & "'"
    End If
End Sub

'==============================================================================
' Leitura da tela
'==============================================================================
' Procura em wnd[0]/usr uma grade (table control) que tenha a coluna TPAMB
Private Function AcharTabelaTPAMB() As String
    Dim usr As Object, ch As Object, c As Long, nome As String
    AcharTabelaTPAMB = ""
    On Error Resume Next
    Set usr = gSession.findById("wnd[0]/usr")
    If usr Is Nothing Then Exit Function
    For Each ch In usr.Children
        If ch.Type = "GuiTableControl" Then
            For c = 0 To ch.Columns.Count - 1
                nome = ""
                nome = UCase(ch.GetCell(0, c).Name)
                If nome = "" Then nome = UCase(ch.Columns(c).Name)
                If InStr(nome, "-TPAMB") > 0 Then
                    AcharTabelaTPAMB = ch.Id
                    Exit Function
                End If
            Next c
        End If
    Next ch
    On Error GoTo 0
End Function

Private Sub MapearColunas(tbl As Object, ByRef cEmp As Long, ByRef cFil As Long, ByRef cMod As Long, ByRef cDat As Long, ByRef cTp As Long)
    Dim c As Long, nome As String
    cEmp = -1: cFil = -1: cMod = -1: cDat = -1: cTp = -1
    For c = 0 To tbl.Columns.Count - 1
        nome = ""
        On Error Resume Next
        nome = UCase(tbl.GetCell(0, c).Name)
        If nome = "" Then nome = UCase(tbl.Columns(c).Name)
        On Error GoTo 0
        If InStr(nome, "-BUKRS") > 0 And cEmp < 0 Then cEmp = c
        If InStr(nome, "-BRANCH") > 0 And cFil < 0 Then cFil = c
        If InStr(nome, "-MODEL") > 0 And cMod < 0 Then cMod = c
        If InStr(nome, "-VALIDFROM") > 0 And cDat < 0 Then cDat = c
        If InStr(nome, "-TPAMB") > 0 And cTp < 0 Then cTp = c
    Next c
End Sub

' Busca recursiva de um campo cujo nome termina com o sufixo (ex.: "-TPAMB")
Private Function AcharCampo(cont As Object, sufixo As String) As Object
    Dim ch As Object, achado As Object, nome As String
    Set AcharCampo = Nothing
    On Error Resume Next
    For Each ch In cont.Children
        nome = ""
        nome = UCase(ch.Name)
        If Right(nome, Len(sufixo)) = UCase(sufixo) Then
            Set AcharCampo = ch
            Exit Function
        End If
        If ch.ContainerType Then
            Set achado = Nothing
            Set achado = AcharCampo(ch, sufixo)
            If Not achado Is Nothing Then
                Set AcharCampo = achado
                Exit Function
            End If
        End If
    Next ch
    On Error GoTo 0
End Function

Private Function LerTPAMB(cel As Object) As String
    Dim v As String
    On Error Resume Next
    v = ""
    If cel.Type = "GuiComboBox" Then
        v = CStr(cel.Key)
        If Trim(v) = "" Then v = CStr(cel.Value)
    Else
        v = CStr(cel.Text)
    End If
    On Error GoTo 0
    v = Trim(v)
    If InStr(v, " ") > 0 Then v = Left(v, InStr(v, " ") - 1)
    LerTPAMB = v
End Function

Private Sub GravarTPAMB(cel As Object, valor As String)
    If cel.Type = "GuiComboBox" Then
        cel.Key = valor
    Else
        cel.Text = valor
    End If
End Sub

Private Function LerCelula(cel As Object) As String
    Dim v As String
    On Error Resume Next
    v = ""
    v = CStr(cel.Key)
    If Trim(v) = "" Then v = CStr(cel.Value)
    If Trim(v) = "" Then v = CStr(cel.Text)
    On Error GoTo 0
    v = Trim(v)
    If InStr(v, " ") > 0 Then v = Left(v, InStr(v, " ") - 1)
    LerCelula = v
End Function

' Texto para o Log descrevendo a tela atual (grades e colunas)
Private Function DescreverTela() As String
    Dim s As String, usr As Object, ch As Object, c As Long, nome As String
    On Error Resume Next
    s = "Titulo='" & gSession.findById("wnd[0]").Text & "' Status='" & LerStatusBar() & "'"
    Set usr = gSession.findById("wnd[0]/usr")
    For Each ch In usr.Children
        If ch.Type = "GuiTableControl" Then
            s = s & " | Grade " & ch.Id & " linhas=" & ch.RowCount & " colunas="
            For c = 0 To ch.Columns.Count - 1
                nome = ""
                nome = ch.GetCell(0, c).Name
                If nome = "" Then nome = ch.Columns(c).Name
                s = s & nome & "(" & ch.GetCell(0, c).Type & ");"
            Next c
        End If
    Next ch
    If InStr(s, "| Grade") = 0 Then
        If Not AcharCampo(usr, "-TPAMB") Is Nothing Then s = s & " | Tela de detalhe com campo " & AcharCampo(usr, "-TPAMB").Id
    End If
    On Error GoTo 0
    DescreverTela = s
End Function

'==============================================================================
' Navegacao SAP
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
               "Abra o SAP, faca logon no ambiente correto e verifique se o Scripting esta habilitado.", _
               vbCritical, TITULO
        ConectarSAP = False
    Else
        ConectarSAP = True
    End If
End Function

' Sai e reentra do zero no SPRO (mesmo caminho da CUST4) e filtra pela empresa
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
            If UCase(Trim(valor)) = UCase(branch) Then
                On Error Resume Next
                tabela.getAbsoluteRow(tabela.verticalScrollbar.Position + r).Selected = True
                gSession.findById(TBL_FILIAIS & "/txtJ_1BBRANCV-BRANCH[0," & r & "]").SetFocus
                On Error GoTo 0
                SelecionarFilial = True
                Exit Function
            End If
        Next r
        If tentativas = 0 And tabela.verticalScrollbar.Position > 0 Then
            tabela.verticalScrollbar.Position = 0
        Else
            If tabela.verticalScrollbar.Position >= tabela.verticalScrollbar.Maximum Then Exit For
            tabela.verticalScrollbar.Position = tabela.verticalScrollbar.Position + visiveis
        End If
    Next tentativas

    SelecionarFilial = False

End Function

' Lista os nos da estrutura de dialogo: "01=texto; 02=texto; ..."
Private Function ListarNos() As String
    Dim tree As Object, chaves As Object, i As Long, k As String, s As String
    On Error Resume Next
    Set tree = gSession.findById(TREE_ESTRUTURA)
    Set chaves = tree.GetAllNodeKeys
    For i = 0 To chaves.Count - 1
        k = ""
        k = CStr(chaves(i))
        s = s & Trim(k) & "=" & TextoNo(tree, k) & "; "
    Next i
    On Error GoTo 0
    ListarNos = s
End Function

Private Function TextoNo(tree As Object, k As String) As String
    Dim t As String
    On Error Resume Next
    t = ""
    t = CStr(tree.GetItemText(k, "Column1"))
    If t = "" Then t = CStr(tree.GetNodeTextByKey(k))
    On Error GoTo 0
    TextoNo = t
End Function

' Duplo clique no no da CUST3 (Painel C10: AUTO ou a chave, ex.: 03)
Private Sub EntrarNoCust3()
    Dim tree As Object, chaves As Object, i As Long, k As String, t As String, alvo As String
    Set tree = gSession.findById(TREE_ESTRUTURA)

    If gNo <> "AUTO" Then
        alvo = gNo
    Else
        alvo = ""
        On Error Resume Next
        Set chaves = tree.GetAllNodeKeys
        For i = 0 To chaves.Count - 1
            k = ""
            k = CStr(chaves(i))
            t = UCase(TextoNo(tree, k))
            If InStr(t, "CONEX") > 0 Or InStr(t, "CONNECT") > 0 Or InStr(t, "CUST3") > 0 Then
                alvo = k
                Exit For
            End If
        Next i
        On Error GoTo 0
        If alvo = "" Then
            Err.Raise vbObjectError + 1101, , "nao identifiquei o no da CUST3 na estrutura de dialogo. Nos: " & ListarNos() & _
                      " -> informe a chave do no em Painel!C10"
        End If
    End If

    tree.selectItem alvo, "Column1"
    tree.ensureVisibleHorizontalItem alvo, "Column1"
    tree.doubleClickItem alvo, "Column1"
    ChecarErroSAP "ao entrar no no " & alvo & " da estrutura de dialogo"
End Sub

Private Sub AbrirSM30()
    FecharPopupsAbertos
    gSession.findById("wnd[0]").maximize
    gSession.findById("wnd[0]/tbar[0]/okcd").Text = "/nSM30"
    gSession.findById("wnd[0]").sendVKey 0
    gSession.findById("wnd[0]/usr/ctxtVIEWNAME").Text = gVisao
    gSession.findById("wnd[0]/usr/btnUPDATE_PUSH").press

    ' Popups informativos (ex.: "dependente de mandante"): confirma
    Dim n As Long, w As Object
    For n = 1 To 3
        Set w = Nothing
        On Error Resume Next
        Set w = gSession.findById("wnd[1]")
        On Error GoTo 0
        If w Is Nothing Then Exit For
        w.sendVKey 0
    Next n
    ChecarErroSAP "ao abrir a visao " & gVisao & " na SM30"
End Sub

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
        gSession.findById("wnd[1]/usr/ctxtKO008-TRKORR").Text = gRequest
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
        Err.Raise vbObjectError + 401, , "popup nao fechou apos salvar (verifique a request " & gRequest & ") - pode nao ter sido gravado"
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
Private Function CarregarParametrosBasicos() As Boolean
    Dim wp As Worksheet
    Set wp = ThisWorkbook.Worksheets(SH_PAINEL)
    gModo = UCase(Trim(CStr(wp.Range(CEL_MODO).Value)))
    If gModo <> "SM30" Then gModo = "SPRO"
    gVisao = UCase(Trim(CStr(wp.Range(CEL_VISAO).Value)))
    If gVisao = "" Then gVisao = "J_1BNFE_CUST3_1V"
    gNo = UCase(Trim(CStr(wp.Range(CEL_NO).Value)))
    If gNo = "" Then gNo = "AUTO"
    If ThisWorkbook.ReadOnly Then
        MsgBox "A planilha esta somente leitura. Clique em Habilitar Edicao (ou salve uma copia local) antes, pois o status e gravado a cada linha.", vbExclamation, TITULO
        CarregarParametrosBasicos = False
        Exit Function
    End If
    CarregarParametrosBasicos = True
End Function

Private Function CarregarParametros() As Boolean

    If Not CarregarParametrosBasicos() Then
        CarregarParametros = False
        Exit Function
    End If

    Dim wp As Worksheet
    Set wp = ThisWorkbook.Worksheets(SH_PAINEL)

    gAlvo = Left(SoDigitos(CStr(wp.Range(CEL_ALVO).Value)), 1)
    If gAlvo <> "1" And gAlvo <> "2" Then
        MsgBox "Escolha em Painel!C6 o novo Tipo de ambiente:" & vbCrLf & _
               "  2 - Homologacao / Qualidade" & vbCrLf & "  1 - Producao", vbExclamation, TITULO
        CarregarParametros = False
        Exit Function
    End If

    gRequest = UCase(Trim(CStr(wp.Range(CEL_REQUEST).Value)))
    If gRequest = "" Then
        gRequest = UCase(Trim(InputBox("Informe a request de customizing (ex.: CD1K9A....)." & vbCrLf & _
                                      "Deixe em branco so se o ambiente nao pedir request.", "Request de transporte")))
        If gRequest <> "" Then wp.Range(CEL_REQUEST).Value = gRequest
    End If

    CarregarParametros = True

End Function

Private Function DescricaoAlvo(v As String) As String
    If v = "1" Then
        DescricaoAlvo = "PRODUCAO"
    Else
        DescricaoAlvo = "HOMOLOGACAO / QUALIDADE"
    End If
End Function

Private Function LinhaPendente(ws As Worksheet, i As Long, fEmp As String, fFil As String, fMod As String) As Boolean
    Dim emp As String, fil As String, modelo As String, st As String
    LinhaPendente = False
    emp = UCase(Trim(CStr(ws.Cells(i, COL_EMP).Value)))
    If emp = "" Then Exit Function
    fil = UCase(Trim(CStr(ws.Cells(i, COL_FIL).Value)))
    modelo = SoDigitos(CStr(ws.Cells(i, COL_MOD).Value))
    If fEmp <> "" Then
        If emp <> fEmp Or fil <> fFil Or modelo <> SoDigitos(fMod) Then Exit Function
    End If
    If UCase(Left(Trim(CStr(ws.Cells(i, COL_ALTERAR).Value)), 1)) = "N" Then Exit Function
    st = UCase(Left(Trim(CStr(ws.Cells(i, COL_ST).Value)), 2))
    If st = "OK" And Trim(CStr(ws.Cells(i, COL_ALVO).Value)) = gAlvo Then Exit Function
    LinhaPendente = True
End Function

Private Function ContarPendentes(fEmp As String, fFil As String, fMod As String) As Long
    Dim ws As Worksheet, i As Long, n As Long
    Set ws = ThisWorkbook.Worksheets(SH_DATA)
    For i = 2 To UltimaLinha(ws)
        If LinhaPendente(ws, i, fEmp, fFil, fMod) Then n = n + 1
    Next i
    ContarPendentes = n
End Function

Private Function ChaveLinha(ws As Worksheet, i As Long) As String
    Dim d As Variant, sd As String
    d = ws.Cells(i, COL_DAT).Value
    If VarType(d) = vbDate Then
        sd = Format(d, "ddmmyyyy")
    Else
        sd = SoDigitos(CStr(d))
    End If
    ChaveLinha = MontarChave(UCase(Trim(CStr(ws.Cells(i, COL_EMP).Value))), _
                             UCase(Trim(CStr(ws.Cells(i, COL_FIL).Value))), _
                             SoDigitos(CStr(ws.Cells(i, COL_MOD).Value)), sd)
End Function

Private Function MontarChave(emp As String, fil As String, modelo As String, dataDig As String) As String
    MontarChave = UCase(Trim(emp)) & "|" & UCase(Trim(fil)) & "|" & SoDigitos(modelo) & "|" & SoDigitos(dataDig)
End Function

Private Sub MarcarRestantes(ws As Worksheet, alvos As Object, status As String)
    Dim k As Variant
    If alvos Is Nothing Then Exit Sub
    For Each k In alvos.Keys
        MarcarLinha ws, CLng(alvos(k)), status
        RegistrarLog "ALTERAR", CStr(ws.Cells(alvos(k), COL_EMP).Value), CStr(ws.Cells(alvos(k), COL_FIL).Value), _
                     CStr(ws.Cells(alvos(k), COL_MOD).Value), CLng(alvos(k)), status
    Next k
    alvos.RemoveAll
End Sub

Private Sub MarcarLinha(ws As Worksheet, ln As Long, status As String)
    ws.Cells(ln, COL_ST).Value = status
    ws.Cells(ln, COL_HR).Value = Now
End Sub

Private Function SoDigitos(s As String) As String
    Dim i As Long, ch As String, r As String
    For i = 1 To Len(s)
        ch = Mid(s, i, 1)
        If ch >= "0" And ch <= "9" Then r = r & ch
    Next i
    SoDigitos = r
End Function

Private Function UltimaLinha(ws As Worksheet) As Long
    UltimaLinha = ws.Cells(ws.Rows.Count, COL_EMP).End(xlUp).Row
End Function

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
    wl.Cells(r, 7).Value = Left(msg, 32000)
End Sub
