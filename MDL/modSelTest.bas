Attribute VB_Name = "modSelTest"
Option Explicit

Private Const STATUS_LABEL_PASS As String = "TESTE PASSOU"
Private Const STATUS_LABEL_FAIL As String = "TESTE FALHOU"

Private Function BuildStatusBadge(ByVal passed As Boolean) As String
    If passed Then
        BuildStatusBadge = "[OK] " & STATUS_LABEL_PASS
    Else
        BuildStatusBadge = "[ERRO] " & STATUS_LABEL_FAIL
    End If
End Function

Private Function BuildStatusHeader(ByVal passed As Boolean, Optional ByVal context As String = "") As String
    BuildStatusHeader = BuildStatusBadge(passed)
    If Len(context) > 0 Then BuildStatusHeader = BuildStatusHeader & " - " & context
End Function

Public Sub SelTest_Run()
    Dim drv As Object
    Dim root As Object
    Dim row As Object
    Dim spans As Object
    Dim log As String
    Dim okAll As Boolean
    Dim statusHeader As String
    Dim errNumber As Long
    Dim errDescription As String

    On Error GoTo FAIL

    log = "[SeleniumVBA - verificação de ambiente]" & vbCrLf
    Set drv = CreateSeleniumVBADriver()
    log = log & "- Referência SeleniumVBA disponível." & vbCrLf

    StartSeleniumVBAChrome drv
    If Not drv.NavigateTo("about:blank") Then
        Err.Raise vbObjectError + 700, "SelTest_Run", "Não foi possível navegar para about:blank."
    End If
    If Not WaitForReadyStateComplete(drv, 10, 250) Then
        Err.Raise vbObjectError + 701, "SelTest_Run", "Chrome não concluiu o carregamento de about:blank."
    End If

    drv.ExecuteScript "document.body.innerHTML='<div id=""divDadosVeiculo""><table><tbody><tr><td><span>AAA0A00</span></td><td><span>REN123</span></td><td><span>XYZ</span></td></tr></tbody></table></div>'"
    Set root = drv.FindElement(By.ID, "divDadosVeiculo")
    Set row = drv.FindElement(By.CssSelector, "table > tbody > tr", root)
    Set spans = row.FindElements(By.CssSelector, "td > span")
    If spans Is Nothing Then
        Err.Raise vbObjectError + 702, "SelTest_Run", "Os seletores de elementos não retornaram os três campos esperados."
    End If
    If spans.count <> 3 Then
        Err.Raise vbObjectError + 702, "SelTest_Run", "Os seletores de elementos não retornaram os três campos esperados."
    End If
    log = log & "- Chrome, JavaScript e seletores de elementos funcionando." & vbCrLf

    If UrlReachable(drv, URL_LOGIN, 20) Then
        log = log & "- Acesso ao DETRANnet confirmado." & vbCrLf
    Else
        log = log & "- AVISO: não foi possível confirmar acesso ao DETRANnet (rede/proxy?)." & vbCrLf
    End If

    okAll = True
    GoTo CLEANUP

FAIL:
    errNumber = Err.Number
    errDescription = Err.Description
    log = log & "- ERRO " & errNumber & ": " & errDescription & vbCrLf
    okAll = False

CLEANUP:
    CloseSeleniumVBADriver drv

    statusHeader = BuildStatusHeader(okAll, "SelTest")
    Debug.Print statusHeader
    Debug.Print log
    WriteLog statusHeader & vbCrLf & log

    If okAll Then
        MsgBox statusHeader & vbCrLf & vbCrLf & log, vbInformation, "SelTest"
    Else
        MsgBox statusHeader & vbCrLf & vbCrLf & log, vbCritical, "SelTest"
    End If
End Sub

Public Sub SmokeTestConsultaDetran()
    Const CAPTION As String = "Smoke Test DETRANNET"

    Dim placaPadrao As String
    Dim PLACA As String
    Dim dados As Collection
    Dim camposObrigatorios As Collection
    Dim faltando As String
    Dim relatorio As String
    Dim campo As Variant
    Dim campoChave As String
    Dim campoRotulo As String
    Dim valor As String
    Dim smokePassed As Boolean
    Dim statusHeader As String

    placaPadrao = GetSetting("ConsultaDetranSC", "SmokeTest", "Placa", "AAA0A00")
    PLACA = UCase$(Trim$(InputBox( _
        "Informe a placa para o smoke test (use uma placa de homologação).", _
        CAPTION, placaPadrao)))
    If Len(PLACA) = 0 Then Exit Sub

    On Error Resume Next
    SaveSetting "ConsultaDetranSC", "SmokeTest", "Placa", PLACA
    If Err.Number <> 0 Then
        WriteLog "SmokeTestConsultaDetran: não foi possível salvar a placa padrão (" & Err.Description & ")."
        Err.Clear
    End If
    On Error GoTo 0
    WriteLog "SmokeTestConsultaDetran: consulta iniciada; conteúdo dos dados omitido do log."

    Set dados = ConsultarDetranRetorno(PLACA)
    If dados Is Nothing Then
        WriteLog "SmokeTestConsultaDetran: nenhum dado retornado pela consulta."
        MsgBox "Falha no smoke test: nenhuma informação foi retornada.", vbExclamation, CAPTION
        Exit Sub
    End If
    If dados.count = 0 Then
        WriteLog "SmokeTestConsultaDetran: nenhum dado retornado pela consulta."
        MsgBox "Falha no smoke test: nenhuma informação foi retornada.", vbExclamation, CAPTION
        Exit Sub
    End If

    Set camposObrigatorios = BuildSmokeTestFieldSpecs()
    For Each campo In camposObrigatorios
        campoChave = CStr(campo(0))
        campoRotulo = CStr(campo(1))
        valor = modSeleniumConsultaNFE.GetValueNFE(dados, campoChave)
        If Len(Trim$(valor)) = 0 Then
            If Len(faltando) > 0 Then faltando = faltando & ", "
            faltando = faltando & campoRotulo
        Else
            relatorio = relatorio & campoRotulo & ": " & valor & vbCrLf
        End If
    Next campo

    smokePassed = (Len(faltando) = 0)
    statusHeader = BuildStatusHeader(smokePassed, "SmokeTest")
    WriteLog statusHeader

    If smokePassed Then
        MsgBox statusHeader & vbCrLf & vbCrLf & "Campos validados:" & vbCrLf & relatorio, vbInformation, CAPTION
    Else
        MsgBox statusHeader & vbCrLf & vbCrLf & "Campos com pendências: " & faltando & vbCrLf & _
               "Verifique o fluxo antes de prosseguir.", vbCritical, CAPTION
    End If
End Sub

Private Function BuildSmokeTestFieldSpecs() As Collection
    Dim specs As New Collection

    AddFieldSpec specs, "Placa", "Placa"
    AddFieldSpec specs, "Renavam", "Renavam"
    AddFieldSpec specs, "PlacaAnterior", "Placa Anterior"
    AddFieldSpec specs, "Tipo", "Tipo"
    AddFieldSpec specs, "Categoria", "Categoria"
    AddFieldSpec specs, "Lugares", "Lugares"
    AddFieldSpec specs, "MarcaModelo", "Marca/Modelo"
    AddFieldSpec specs, "FabricacaoModelo", "Fabricação/Modelo"
    AddFieldSpec specs, "Combustivel", "Combustível"
    AddFieldSpec specs, "Cor", "Cor"
    AddFieldSpec specs, "Carroceria", "Carroceria"
    AddFieldSpec specs, "CategoriaDpvat", "Categoria DPVAT"
    AddFieldSpec specs, "NomeProprietarioAtual", "Nome do Proprietário Atual"
    AddFieldSpec specs, "NomePrincipalCondutor", "Nome do Principal Condutor"
    AddFieldSpec specs, "RecadastroDetran", "Recadastrado DETRAN"
    AddFieldSpec specs, "NomeProprietarioAnterior", "Nome do Proprietário Anterior"
    AddFieldSpec specs, "MunicipioEmplacamento", "Município de Emplacamento"
    AddFieldSpec specs, "Licenciamento", "Licenciado"
    AddFieldSpec specs, "DataDeAquisicao", "Data de aquisição"
    AddFieldSpec specs, "Situacao", "Situação"
    AddFieldSpec specs, "Observacao", "Observação"
    AddFieldSpec specs, "RestricaoAVenda", "Restrição à venda"
    AddFieldSpec specs, "InformacoesPendentes", "Informações pendentes do SNG"
    AddFieldSpec specs, "Restricoes", "Restrições"
    AddFieldSpec specs, "Chassi", "Chassi"
    AddFieldSpec specs, "NumeroDoMotor", "Número do Motor"
    AddFieldSpec specs, "NumeroDoCambio", "Número do Câmbio"
    AddFieldSpec specs, "DataInclusaoNoCadastro", "Data de Inclusão no Cadastro"
    AddFieldSpec specs, "QuantidadeDeEixos", "Quantidade de Eixos"
    AddFieldSpec specs, "NumeroDoEixoTraseiro", "Número do Eixo Traseiro"
    AddFieldSpec specs, "NumeroDoEixoAuxiliar", "Número do Eixo Auxiliar"
    AddFieldSpec specs, "NumeroDaCarroceria", "Número da Carroceria"
    AddFieldSpec specs, "Potencia", "Potência"
    AddFieldSpec specs, "Cilindradas", "Cilindradas"
    AddFieldSpec specs, "CapacidadeDeCargaTonelada", "Capacidade de Carga (Ton.)"
    AddFieldSpec specs, "PesoBrutoTotal", "Peso Bruto Total (PBT)"
    AddFieldSpec specs, "CapacidadeMaximaTracao", "Capacidade Máxima de Tração (CMT)"

    Set BuildSmokeTestFieldSpecs = specs
End Function

Private Sub AddFieldSpec(ByRef specs As Collection, ByVal key As String, ByVal label As String)
    specs.Add Array(key, label)
End Sub

Private Function UrlReachable(ByVal drv As Object, ByVal url As String, ByVal timeoutSeconds As Long) As Boolean
    On Error GoTo FAILED
    If Not drv.NavigateTo(url) Then Exit Function
    UrlReachable = WaitForReadyStateComplete(drv, timeoutSeconds, 250)
    Exit Function

FAILED:
    UrlReachable = False
End Function
