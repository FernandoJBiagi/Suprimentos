Attribute VB_Name = "ME42_Exclusao_Massa"
'==============================================================================
' ME42 - Exclusão em massa de itens de Solicitação de Cotação (RFQ)
' Lins Agroindustrial - Suprimentos
'
' Como funciona:
'   1. Lê a aba "Exclusao_RFQ" (Nº cotação na col. A, item na col. B).
'   2. Agrupa os itens por cotação: abre cada RFQ UMA vez na ME42,
'      marca todos os itens informados para eliminação e grava uma vez só.
'   3. Escreve na planilha o status, a mensagem do SAP e data/hora.
'
' Segurança:
'   - Modo teste (célula B2 = "S"): só abre a RFQ e confere se o item existe,
'     NÃO elimina e NÃO grava.
'   - Linhas com status "OK - Eliminado" são puladas (pode rodar de novo).
'   - Se nenhum item da RFQ for eliminado, sai sem gravar.
'
' Pré-requisitos: SAP GUI aberto e logado, scripting habilitado
' (RZ11 sapgui/user_scripting = TRUE e opção ativada no SAP GUI).
'==============================================================================
Option Explicit

' ---------- Layout da planilha ----------
Private Const NOME_ABA As String = "Exclusao_RFQ"
Private Const CEL_MODO_TESTE As String = "B2"
Private Const LINHA_INICIAL As Long = 5     ' primeira linha de dados
Private Const COL_RFQ As Long = 1           ' A - Nº da cotação
Private Const COL_ITEM As Long = 2          ' B - Item
Private Const COL_STATUS As Long = 3        ' C - Status
Private Const COL_MSG As Long = 4           ' D - Mensagem SAP
Private Const COL_DATA As Long = 5          ' E - Data/hora processamento

' ---------- IDs SAP (gravados na ME42) ----------
Private Const ID_OKCODE As String = "wnd[0]/tbar[0]/okcd"
Private Const ID_CAMPO_RFQ As String = "wnd[0]/usr/ctxtRM06E-ANFNR"
Private Const ID_TABELA As String = "wnd[0]/usr/tblSAPMM06ETC_0320"
Private Const ID_COL_ITEM As String = "/txtRM06E-ANFPS[0,"   ' + linha visível + "]"
Private Const ID_BTN_ELIMINAR As String = "wnd[0]/tbar[1]/btn[14]"
Private Const ID_BTN_GRAVAR As String = "wnd[0]/tbar[0]/btn[11]"
Private Const ID_POPUP_SIM As String = "wnd[1]/usr/btnSPOP-OPTION1"
Private Const ID_SBAR As String = "wnd[0]/sbar"

Private Const STATUS_OK As String = "OK - Eliminado"

Private sess As Object   ' sessão SAP GUI

'==============================================================================
' ROTINA PRINCIPAL (associe ao botão)
'==============================================================================
Public Sub ExcluirItensCotacao()
    Dim ws As Worksheet, ultLinha As Long, lin As Long
    Dim modoTeste As Boolean, rfq As String, itemTxt As String
    Dim grupos As Object, chave As Variant
    Dim qtdItens As Long, resp As VbMsgBoxResult

    Set ws = ThisWorkbook.Worksheets(NOME_ABA)
    modoTeste = (UCase(Trim(ws.Range(CEL_MODO_TESTE).Value)) <> "N")
    ultLinha = ws.Cells(ws.Rows.Count, COL_RFQ).End(xlUp).Row
    If ultLinha < LINHA_INICIAL Then
        MsgBox "Nenhuma cotação informada a partir da linha " & LINHA_INICIAL & ".", vbExclamation
        Exit Sub
    End If

    ' --- Valida e agrupa linhas por cotação (Dictionary: RFQ -> Collection de linhas)
    Set grupos = CreateObject("Scripting.Dictionary")
    For lin = LINHA_INICIAL To ultLinha
        rfq = Trim(CStr(ws.Cells(lin, COL_RFQ).Value))
        itemTxt = Trim(CStr(ws.Cells(lin, COL_ITEM).Value))

        If rfq = "" And itemTxt = "" Then GoTo Proxima
        If Left(ws.Cells(lin, COL_STATUS).Value, Len(STATUS_OK)) = STATUS_OK Then GoTo Proxima

        If Not IsNumeric(rfq) Or Len(rfq) > 10 Then
            GravarResultado ws, lin, "ERRO", "Nº de cotação inválido"
            GoTo Proxima
        End If
        If Not IsNumeric(itemTxt) Or itemTxt = "" Then
            GravarResultado ws, lin, "ERRO", "Item inválido"
            GoTo Proxima
        End If

        If Not grupos.Exists(rfq) Then grupos.Add rfq, New Collection
        grupos(rfq).Add lin
        qtdItens = qtdItens + 1
Proxima:
    Next lin

    If qtdItens = 0 Then
        MsgBox "Nada a processar (linhas vazias, inválidas ou já eliminadas).", vbInformation
        Exit Sub
    End If

    ' --- Confirmação do usuário
    resp = MsgBox(IIf(modoTeste, "MODO TESTE (não elimina, não grava)" & vbCrLf & vbCrLf, _
                  "ATENÇÃO: os itens serão ELIMINADOS e gravados no SAP." & vbCrLf & vbCrLf) & _
                  qtdItens & " item(ns) em " & grupos.Count & " cotação(ões)." & vbCrLf & _
                  "Confirma?", vbYesNo + IIf(modoTeste, vbQuestion, vbExclamation), "ME42 - Exclusão em massa")
    If resp <> vbYes Then Exit Sub

    If Not ConectarSAP() Then
        MsgBox "Não foi possível conectar ao SAP GUI." & vbCrLf & _
               "Verifique se o SAP está aberto, logado e com scripting habilitado.", vbCritical
        Exit Sub
    End If

    Application.ScreenUpdating = False
    For Each chave In grupos.Keys
        ProcessarCotacao ws, CStr(chave), grupos(chave), modoTeste
        DoEvents
    Next chave
    Application.ScreenUpdating = True

    ' Volta para a tela inicial do SAP
    On Error Resume Next
    sess.findById(ID_OKCODE).Text = "/n"
    sess.findById("wnd[0]").sendVKey 0
    On Error GoTo 0

    MsgBox "Processamento concluído. Confira as colunas Status e Mensagem SAP.", vbInformation
End Sub

'==============================================================================
' Processa uma cotação com todos os seus itens
'==============================================================================
Private Sub ProcessarCotacao(ws As Worksheet, rfq As String, linhas As Collection, modoTeste As Boolean)
    Dim lin As Variant, itemNum As Long, linhaAbs As Long
    Dim qtdEliminados As Long, msgTipo As String, msgTxt As String

    On Error GoTo ErroGeral

    ' 1. Abre a ME42 e informa a cotação
    sess.findById(ID_OKCODE).Text = "/nME42"
    sess.findById("wnd[0]").sendVKey 0
    sess.findById(ID_CAMPO_RFQ).Text = rfq
    sess.findById("wnd[0]").sendVKey 0
    FecharPopupInformativo

    ' Mensagem de aviso (W) na tela inicial: confirma com Enter
    If Existe(ID_CAMPO_RFQ) And MsgTipoSbar() = "W" Then
        sess.findById("wnd[0]").sendVKey 0
        FecharPopupInformativo
    End If

    ' Não chegou na lista de itens: cotação inexistente, bloqueada etc.
    If Not Existe(ID_TABELA) Then
        msgTxt = MsgTextoSbar()
        If msgTxt = "" Then msgTxt = "Não foi possível abrir a cotação"
        For Each lin In linhas
            GravarResultado ws, CLng(lin), "ERRO", msgTxt
        Next lin
        Exit Sub
    End If

    ' 2. Para cada item: localiza na tabela e elimina
    For Each lin In linhas
        itemNum = CLng(ws.Cells(CLng(lin), COL_ITEM).Value)
        linhaAbs = LocalizarItem(itemNum)

        If linhaAbs < 0 Then
            GravarResultado ws, CLng(lin), "ERRO", "Item " & itemNum & " não encontrado na cotação"
        ElseIf modoTeste Then
            GravarResultado ws, CLng(lin), "TESTE OK", "Item localizado (linha " & linhaAbs + 1 & "), nada foi alterado"
        Else
            If EliminarLinha(linhaAbs, msgTxt) Then
                qtdEliminados = qtdEliminados + 1
                GravarResultado ws, CLng(lin), "PENDENTE", "Marcado p/ eliminação, aguardando gravação"
            Else
                GravarResultado ws, CLng(lin), "ERRO", msgTxt
            End If
        End If
    Next lin

    ' 3. Grava (só se algo foi eliminado e não é teste)
    If modoTeste Or qtdEliminados = 0 Then
        SairSemGravar
        Exit Sub
    End If

    sess.findById(ID_BTN_GRAVAR).press
    If Existe(ID_POPUP_SIM) Then sess.findById(ID_POPUP_SIM).press   ' confirma gravação, se pedir
    FecharPopupInformativo

    msgTipo = MsgTipoSbar()
    msgTxt = MsgTextoSbar()

    For Each lin In linhas
        If ws.Cells(CLng(lin), COL_STATUS).Value = "PENDENTE" Then
            If msgTipo = "E" Or msgTipo = "A" Then
                GravarResultado ws, CLng(lin), "ERRO", "Falha ao gravar: " & msgTxt
            Else
                GravarResultado ws, CLng(lin), STATUS_OK, msgTxt
            End If
        End If
    Next lin
    Exit Sub

ErroGeral:
    msgTxt = "Erro de script: " & Err.Description
    For Each lin In linhas
        If ws.Cells(CLng(lin), COL_STATUS).Value = "" Or ws.Cells(CLng(lin), COL_STATUS).Value = "PENDENTE" Then
            GravarResultado ws, CLng(lin), "ERRO", msgTxt & " (cotação NÃO gravada)"
        End If
    Next lin
    On Error Resume Next
    SairSemGravar
End Sub

'==============================================================================
' Procura o item na tabela, rolando a tela. Retorna a linha absoluta ou -1.
'==============================================================================
Private Function LocalizarItem(itemNum As Long) As Long
    Dim tbl As Object, pos As Long, r As Long, vis As Long, total As Long
    Dim cel As Object, txt As String

    LocalizarItem = -1
    Set tbl = sess.findById(ID_TABELA)
    total = tbl.RowCount
    vis = tbl.VisibleRowCount
    pos = 0

    Do While pos < total
        tbl.verticalScrollbar.Position = pos
        Set tbl = sess.findById(ID_TABELA)        ' re-obtém após rolagem
        For r = 0 To vis - 1
            If pos + r >= total Then Exit Do
            Set cel = sess.findById(ID_TABELA & ID_COL_ITEM & r & "]", False)
            If cel Is Nothing Then Exit Do
            txt = Trim(cel.Text)
            If txt = "" Then Exit Do              ' fim dos itens (linhas em branco)
            If IsNumeric(txt) Then
                If CLng(txt) = itemNum Then
                    LocalizarItem = pos + r
                    Exit Function
                End If
            End If
        Next r
        pos = pos + vis
    Loop
End Function

'==============================================================================
' Seleciona a linha, pressiona "Eliminar" e confirma o popup.
'==============================================================================
Private Function EliminarLinha(linhaAbs As Long, ByRef msgErro As String) As Boolean
    Dim tbl As Object, tipo As String

    Set tbl = sess.findById(ID_TABELA)
    tbl.verticalScrollbar.Position = linhaAbs     ' deixa a linha visível
    Set tbl = sess.findById(ID_TABELA)
    tbl.getAbsoluteRow(linhaAbs).Selected = True

    sess.findById(ID_BTN_ELIMINAR).press
    If Existe(ID_POPUP_SIM) Then sess.findById(ID_POPUP_SIM).press   ' "Eliminar item?" -> Sim
    FecharPopupInformativo

    tipo = MsgTipoSbar()
    If tipo = "E" Or tipo = "A" Then
        msgErro = MsgTextoSbar()
        ' Desmarca a linha para não afetar o próximo item
        On Error Resume Next
        Set tbl = sess.findById(ID_TABELA)
        tbl.getAbsoluteRow(linhaAbs).Selected = False
        On Error GoTo 0
        EliminarLinha = False
    Else
        EliminarLinha = True
    End If
End Function

'==============================================================================
' Utilitários
'==============================================================================
Private Function ConectarSAP() As Boolean
    Dim sapGui As Object, app As Object, conn As Object
    On Error GoTo Falha
    Set sapGui = GetObject("SAPGUI")
    Set app = sapGui.GetScriptingEngine
    If app.Children.Count = 0 Then GoTo Falha
    Set conn = app.Children(0)                    ' primeira conexão aberta
    If conn.Children.Count = 0 Then GoTo Falha
    Set sess = conn.Children(0)                   ' primeira janela (sessão)
    ConectarSAP = True
    Exit Function
Falha:
    ConectarSAP = False
End Function

Private Function Existe(id As String) As Boolean
    Existe = Not (sess.findById(id, False) Is Nothing)
End Function

Private Function MsgTipoSbar() As String
    On Error Resume Next
    MsgTipoSbar = sess.findById(ID_SBAR).MessageType
End Function

Private Function MsgTextoSbar() As String
    On Error Resume Next
    MsgTextoSbar = sess.findById(ID_SBAR).Text
End Function

' Fecha popups informativos (wnd[1]) que não sejam de confirmação
Private Sub FecharPopupInformativo()
    Dim n As Integer
    Do While Existe("wnd[1]") And n < 5
        sess.findById("wnd[1]").sendVKey 0
        n = n + 1
    Loop
End Sub

' Sai da transação sem gravar (usado quando nada foi alterado)
Private Sub SairSemGravar()
    sess.findById(ID_OKCODE).Text = "/n"
    sess.findById("wnd[0]").sendVKey 0
    ' Se o SAP perguntar algo (houve alteração), responde "Não" para não gravar
    If Existe("wnd[1]/usr/btnSPOP-OPTION2") Then sess.findById("wnd[1]/usr/btnSPOP-OPTION2").press
End Sub

Private Sub GravarResultado(ws As Worksheet, lin As Long, status As String, msg As String)
    ws.Cells(lin, COL_STATUS).Value = status
    ws.Cells(lin, COL_MSG).Value = msg
    ws.Cells(lin, COL_DATA).Value = Now
    ws.Cells(lin, COL_DATA).NumberFormat = "dd/mm/yyyy hh:mm:ss"
    Select Case status
        Case STATUS_OK, "TESTE OK": ws.Cells(lin, COL_STATUS).Interior.Color = RGB(198, 239, 206)
        Case "ERRO":                ws.Cells(lin, COL_STATUS).Interior.Color = RGB(255, 199, 206)
        Case Else:                  ws.Cells(lin, COL_STATUS).Interior.Color = RGB(255, 235, 156)
    End Select
End Sub

' Limpa status/mensagens para reprocessar (associe a um 2º botão, opcional)
Public Sub LimparResultados()
    Dim ws As Worksheet, ultLinha As Long
    Set ws = ThisWorkbook.Worksheets(NOME_ABA)
    ultLinha = ws.Cells(ws.Rows.Count, COL_RFQ).End(xlUp).Row
    If ultLinha < LINHA_INICIAL Then Exit Sub
    With ws.Range(ws.Cells(LINHA_INICIAL, COL_STATUS), ws.Cells(ultLinha, COL_DATA))
        .ClearContents
        .Interior.ColorIndex = xlNone
    End With
End Sub
