<%@ LANGUAGE="VBSCRIPT" %>
<% option explicit %>

<!DOCTYPE html>

<html>
<head>
  <meta charset="iso-8859-1">
  <meta http-equiv="X-UA-Compatible" content="IE=edge">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <meta name="description" content="" />
  <meta name="keywords" content="" />
  <meta name="author" content="por Ailton" />
  <link rel="icon" href="img/icon.png" type="image/x-icon">
  <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.2.2/dist/css/bootstrap.min.css" rel="stylesheet" integrity="sha384-Zenh87qX5JnK2Jl0vWa8Ck2rdkQ2Bzep5IDxbcnCeuOxjzrPF/et3URy9Bv1WTRi" crossorigin="anonymous">

  <!-- #INCLUDE FILE="setexclusivo.asp" -->

  <script type="text/JavaScript">
    function up(lstr){ // converte minusculas em maiusculas
      var str=lstr.value; //obtem o valor
      lstr.value=str.toUpperCase(); //converte as strings e retorna ao campo
    }
    function down(lstr){ // converte maiusculas em minusculas
      var str=lstr.value; //obtem o valor
      lstr.value=str.toLowerCase(); //converte as strings e retorna ao campo
    }

    document.getElementById("valor").addEventListener("change", function(){
      this.value = parseFloat(this.value).toFixed(2);
    });
  </script>

  <%
  Response.Write("<title>" & title & " | Inclus&atilde;o Contas a Receber</title>")
  LoggedIn = Session("loginID")

  If LoggedIn <> "" Then

    '============IF IS A POST BACK============
    DIM fLogin, fNome, fFisJur, fTelefone, fCelular, fFornec, I, fNrDoc, fConta, fValor, fContaDes, dNomeConta, dNumConta
    DIM iPesFirst, iPesLast, qParcelas, mesmoDia, valorParc, descricao, numDoc, dataEmissao, diasParc, primVenc, venc
    Dim idVrParc, idVenc, fvenc, aValor, aVenc, fDoc, xDia, dia, mes, ano, qErro, chaveArray, valorArray
    Dim aErro

    erronumero = 0
    qErro = 0
    
    Set aErro = CreateObject("Scripting.Dictionary")

    postback = request.form("ispostback")

    if postback = "" then
      Set dConn = Server.CreateObject("ADODB.Connection")
      dConn.Open "PROVIDER=MICROSOFT.JET.OLEDB.4.0;DATA SOURCE=" & database_path

      Set dataRS = Server.CreateObject("ADODB.recordset")
      StrSQL = "SELECT ID_04, NOME_04, CPFCNPJ_04 FROM PESSOAS_04 WHERE ATIVO_04 = 'S' order by NOME_04;"
      dataRS.Open StrSQL, dConn, 1, 3

      contregistro = dataRS.recordcount
      if contregistro > 0 then
        dataPes = dataRS.GetRows()
        iPesFirst = LBound(dataPes, 2)
        iPesLast  = UBound(dataPes, 2)
      End If
    End If

    if postback = 3 then
      idp = Request.Form("idp")
      qParcelas = Request.Form("nrparcelas")
      mesmoDia = replace(Request.Form("diavenc"), "'", "''")
      valorParc = corrigeValor(Request.Form("valor"))
      descricao = Request.Form("descricao")
      numDoc = Request.Form("nrdoc")
      dataEmissao = Request.Form("dtdesc")
      diasParc = Request.Form("nrdias")
      primVenc = Request.Form("vencim")
      fContaDes = replace(Request.Form("contades"), "'", "''")
      fNome = Request.Form("nomepessoa")
      If (diasParc <> 30) and (mesmoDia = "on") Then
        erronumero = 1
        qErro = qErro + 1
        aErro.Add qErro, "Para parcelas com vencimento no mesmo dia a quantidade de dias entre parcelas deve ser igual a 30."
      End If
      If (fContaDes = "0") Then
        erronumero = 3
        qErro = qErro + 1
        aErro.Add qErro, "Deve ser informada a conta banc&aacute;ria que ser&aacute; creditada a conta a Receber."

      End If
      if valorParc = "" then
        valorParc = 0
      End If
      If (valorParc < 0.01) Then
        erronumero = 4
        qErro = qErro + 1
        aErro.Add qErro, "O Valor da parcela deve ser maior que Zero."
      End If
      If (qErro > 0) Then
        postback = "2"
      End If
      If (qParcelas = 1) Then
        postback = "1"
      End If
    End If

    if postback = 2 then
      Set dConn = Server.CreateObject("ADODB.Connection")
      dConn.Open "PROVIDER=MICROSOFT.JET.OLEDB.4.0;DATA SOURCE=" & database_path

      if qErro = 0 then
        idp = request.form("idpessoa")
      End If
      If (request.form("cadfor") = 1) Then
        fCpf = Request.Form("cpf")
        fNome = request.form("nomepessoa")
        if len(fCpf) > 11 then
          fFisJur = "J"
        else
          fFisJur = "F"
        End If
        fTelefone = request.form("Telefone")
        fCelular = request.form("Celular")

        Set dataRS = Server.CreateObject("ADODB.recordset")
        StrSQL = "PESSOAS_04"
        dataRS.Open StrSQL, dConn, 1, 3
        dataRS.AddNew

        dataRS("NOME_04") = fNome
        dataRS("FISJUR_04") = fFisJur
        dataRS("CPFCNPJ_04") = fCpf
        dataRS("Telefone_04") = fTelefone
        dataRS("Celular_04") = fCelular
        dataRS("ATIVO_04") = "S"
        dataRS("DTINC_04") = date()

        dataRS.Update
        dataRS.Close
        Set dataRS = Nothing

        Set dataRS = Server.CreateObject("ADODB.recordset")
        StrSQL = "SELECT ID_04, NOME_04, CPFCNPJ_04 FROM PESSOAS_04 WHERE CPFCNPJ_04 = '" & fCpf & "';"
        dataRS.Open StrSQL, dConn, 1, 3

        contregistro = dataRS.recordcount
        if contregistro > 0 then
          dataPes = dataRS.GetRows()
          idp = dataPes(0,0)
          fNome = dataPes(1,0)
          fCpf = dataPes(2,0)
        Else
          Response.Write("<br />Fornecedor N&atilde;o Encontrado!")
          Response.End
        End If

        dataRS.Close
        Set dataRS = Nothing
      End If

      if idp = "" then
          idp = 0
      End If
      if idp > 0 then
        Set dataRS = Server.CreateObject("ADODB.recordset")
        StrSQL = "SELECT ID_04, NOME_04, CPFCNPJ_04 FROM PESSOAS_04 WHERE ID_04 = " & idp & ";"
        dataRS.Open StrSQL, dConn, 1, 3

        contregistro = dataRS.recordcount
        if contregistro > 0 then
          dataPes = dataRS.GetRows()
          idp = dataPes(0,0)
          fNome = dataPes(1,0)
          fCpf = dataPes(2,0)
        Else
          Response.Write("<br />Fornecedor N&atilde;o Encontrado!")
          Response.End
        End If

        dataRS.Close
        Set dataRS = Nothing
      Else
        fNome = Null
      End If

      ' PESQUISANDO A PESSOA NA TABELA PESSOAS_04 PARA PEGAR A SUA ID

      ' fCpf = replace(request.form("cpf"), "'", "''")
      Set dataRS = Server.CreateObject("ADODB.recordset")
      StrSQL = "SELECT ID_04, NOME_04 FROM PESSOAS_04 WHERE CPFCNPJ_04 = '" & fCpf & "';"
      dataRS.Open StrSQL, dConn, 1, 3

      contregistro = dataRS.recordcount
      if contregistro > 0 then
        dataPes = dataRS.GetRows()
        idp = dataPes(0,0)
        fNome = dataPes(1,0)
      End If

      dataRS.Close
      Set dataRS = Nothing

      ' CARREGANDO AS CONTAS CADASTRADOS
      
      Set dataRS = Server.CreateObject("ADODB.recordset")
      StrSQL = "SELECT ID_05, NRCONTA_05, NOMECONTA_05 FROM CONTA_05 WHERE ATIVO_05 = 'S';"

      dataRS.Open StrSQL, dConn, 1, 3

      contregistro = dataRS.recordcount
      if contregistro > 0 then
        dataConta = dataRS.GetRows()
        iConFirst = LBound(dataConta, 2)
        iConLast  = UBound(dataConta, 2)
        If (qErro > 0) Then
          For i = iConFirst To iConLast Step 1
            If (dataConta(0,i) = Int(fContaDes)) Then
              dNomeConta = dataConta(2,I)
              dNumConta = dataConta(1,I)
            End If
          Next
        End If
      End If

      dataRS.Close
      Set dataRS = Nothing

      if contregistro < 1 then
        response.write "Nao e possivel cadastrar cheque sem nenhuma conta cadastrada."
        response.end
      End If
      dconn.close
      set dconn = nothing

    End If

    if postback = 1 then
      
      Set dConn = Server.CreateObject("ADODB.Connection")
      dConn.Open "PROVIDER=MICROSOFT.JET.OLEDB.4.0;DATA SOURCE=" & database_path

      ' SE A PESSOA NÃO TIVER CADASTRADA ENTÃO INSERE NO CADASTRO DE PESSOAS
      fCpf = replace(request.form("cpf"), "'", "''")

      ' INSERINDO A CONTA A RECEBER NA TABELA RECEBER_09

      fContaDes = replace(request.form("contades"), "'", "''")
      idp = request.form("idp")
      descricao = Request.Form("descricao")
      fNrDoc = replace(request.form("nrdoc"), "'", "''")
      dataEmissao = Request.Form("dtdesc")
      If (qParcelas <> 1) Then
        qParcelas = Request.Form("qParc")
      End If
      For i = 1 To qParcelas Step 1
        If (qParcelas <> 1) Then
          fDoc = fNrDoc & "-" & I & "/" & qParcelas
          idVenc = "venc" & i
          idVrParc = "parc" & i
          fValor = request.form(idVrParc)
          venc = replace(Request.Form(idVenc), "'", "''")
        Else
          fDoc = fNrDoc
          venc = Request.Form("vencim")
          fValor = corrigeValor(Request.Form("valor"))
        End If

        Set dataRS = Server.CreateObject("ADODB.recordset")
        StrSQL = "RECEBER_09"
        dataRS.Open StrSQL, dConn, 1, 3
        dataRS.AddNew

        dataRS("PESSOAS_04_ID_04") = idp
        dataRS("CONTA_05_ID_05") = fContaDes
        dataRS("DESCRICAO_09") = descricao
        dataRS("NRDOC_09") = fDoc
        dataRS("ATIVO_09") = "S"
        dataRS("VALOR_09") = cDbl(fValor)
        dataRS("DTINC_09") = date()
        dataRS("VENCIMENTO_09") = venc
        dataRS("EMISSAO_09") = request.form("dtdesc")
        dataRS("STATUS_09") = "A"   ' A - ABERTO / P - PAGO

        dataRS.Update
        dataRS.Close
        Set dataRS = Nothing
      Next

      'Response.End

      dconn.close
      set dconn = nothing

    end if ' postback = 1


  end if ' LoggedIn
  %>
</head>

<body>

  <!-- INÍCIO DO CABEÇALHO -->

  <div class="container" style="padding: 1%; background-color: darkgreen;">
    <div class="container text-left">
      <div class="row align-items-start">
        <div class="col-8">
          <a href="inicio.asp"><img src="./img/des_logo_250.png" height="45px" /></a>
          <span style="color: white; font-size: larger;margin-left: 2%;"><% Response.Write(title) %></span>
        </div>
        <div class="col-4" style="text-align: right;">
          <a href="inicio.asp" class="btn btn-outline-light btn-sm" style="line-height: 40px;">In&iacute;cio</a>
        </div>
      </div>
    </div>
  </div>
 
    <!-- FIM DO CABEÇALHO -->
  <% If LoggedIn <> "" Then %>
    <!-- aqui começa o formulário -->

    <div class="container mt-5">
      <div class="row">
        <div class="col-lg-12 col-md-12 col-sm-12 col-xs-12">
          <div class="card">
            <div class="card-body">
              <h5 class="card-title">Inclus&atilde;o de Contas a Receber</h5>
              <p class="card-text">Preencha os dados abaixo para cadastrar uma nova <code>Conta a Receber</code>.</p>
              <% 
              if (postback = "") then
                %>

                <form class="row g-3" action="inccontareceber.asp" method="post" name="form1" id="form1">

                  <div class="mb-3">
                    <label for="idpessoa" class="form-label">Selecione o Fornecedor</label>
                    <select name="idpessoa" id="idpessoa" class="form-select form-select-lg mb-3" aria-label="">
                      <option value="0">NOVO FORNECEDOR</option>
                      <% 
                      For I = iPesFirst to iPesLast 
                        response.Write("<option value='" & dataPes(0,I) & "'>" & dataPes(1,I) & "</option>")
                      Next 
                      %>
                    </select>
                  </div>
                  <div class="d-grid gap-2 d-md-block">
                    <button name="Enviar" type="submit" id="enviar" class="btn btn-primary">Continuar</button>
                    <a class="btn btn-outline-secondary" href="listacontareceber.asp" role="button">Listar</a>
                  </div>
                  <input type="hidden" name="ispostback" value="2">
                </form>
                <% 
              End If
              ' if ((postback = 2) and (idp > 0)) or ((erronumero > 0) and (erronumero < 5)) then
              if ((postback = 2) and (idp > 0)) then
                if (qErro > 0) then
                  chaveArray = aErro.Keys
                  valorArray = aErro.Items
                  For i = 0 To aErro.Count - 1 Step 1
                    response.write "<div class='alert alert-warning' role='alert' style='text-align: center;'>"
                      response.write valorArray(i)
                    response.write "</div>"
                  Next
                Else
                  dataEmissao = Date
                  dataEmissao = mid(dataEmissao,7,4) & "-" & mid(dataEmissao, 4,2) & "-" & mid(dataEmissao, 1,2)
                  qParcelas = 1
                  diasParc = 30
                End If
                %>
                <form class="row g-3" action="inccontareceber.asp" method="post" name="form1" id="form1">
                  <div class="mb-3">
                    <label for="nomepessoa" class="form-label">Fornecedor</label>
                    <% Response.Write("<input type='text' class='form-control form-control-lg' id='nomepessoa' name='nomepessoa' value='" & fNome & "' maxlength='50' readonly />") %>
                  </div>
                  <div class="mb-3">
                    <label for="nrdoc" class="form-label">N&uacute;mero do Documento</label>
                    <% Response.Write("<input type='text' class='form-control form-control-lg' id='nrdoc' name='nrdoc' maxlength='15' value='" & numDoc & "' required />") %>
                  </div>
                  <div class="mb-3">
                    <label for="dtdesc" class="form-label">Data de Emiss&atilde;o</label>
                    <% Response.Write("<input type='date' class='form-control form-control-lg' id='dtdesc' name='dtdesc' placeholder='dd-mm-yyyy' value='" & dataEmissao & "' min='1997-01-01' max='2050-12-31' required />") %>
                  </div>
                  <div class="mb-3">
                    <label for="descricao" class="form-label">Descri&ccedil;&atilde;o</label>
                    <% Response.Write("<input type='text' class='form-control form-control-lg' id='descricao' name='descricao' maxlength='50' value='" & descricao & "' />") %>
                  </div>
                  <div class="mb-3">
                    <label for="valor" class="form-label">Valor da Parcela</label>
                    <% Response.Write("<input type='text' class='form-control form-control-lg' id='valor' name='valor' maxlength='20' value='' onkeypress='return valorOnly(event);' />") %>
                  </div>
                  <div class="mb-3">
                    <label for="nrparcelas" class="form-label">N&uacute;mero de Parcelas</label>
                    <% Response.Write("<input type='number' class='form-control form-control-lg' id='nrparcelas' name='nrparcelas' min='1' max='120' value='" & qParcelas & "' />") %>
                  </div>
                  <div class="mb-3">
                    <label for="nrdias" class="form-label">N&uacute;mero de Dias Entre Parcelas</label>
                    <% Response.Write("<input type='number' class='form-control form-control-lg' id='nrdias' name='nrdias' min='1' max='92' value='" & diasParc & "' />") %>
                  </div>
                  <div class="mb-3">
                    <label for="vencim" class="form-label">Primeiro Vencimento</label>
                    <% Response.Write("<input type='date' class='form-control form-control-lg' id='vencim' name='vencim' placeholder='dd-mm-yyyy' value='" & primVenc & "' min='1997-01-01' max='2050-12-31' required />") %>
                  </div>
                  <div class="form-check" style="margin-left: 10px;">
                    <label class="form-check-label" for="diavenc">Vencimentos no Mesmo dia</label>
                    <% If (mesmoDia = "on") Then %>
                      <input class="form-check-input" type="checkbox" id="diavenc" name="diavenc" checked>
                    <% Else %>
                      <input class="form-check-input" type="checkbox" id="diavenc" name="diavenc">
                    <% End If %>
                  </div>
                  <div class="mb-3">
                    <label for="contades" class="form-label">conta</label>
                    <select name="contades" id="contades" class="form-select form-select-lg mb-3" aria-label="">

                      <% 
                      If (qErro > 0) Then
                        Response.Write("<option value='" & fContaDes & "' selected>'" & dNumConta & " - " & dNomeConta & "'</option>")
                      Else
                        Response.Write("<option value='0' selected>Selecione a conta para creditar</option>")
                      End If
                      For I = iConFirst to iConLast 
                        response.Write("<option value='" & dataConta(0,I) & "'>" & dataConta(1,I) & " - " & dataConta(2,I) & "</option>")
                      Next 
                      %>
                    </select>
                  </div>
                  <div class="d-grid gap-2 d-md-block">
                    <button name="Enviar" type="submit" id="enviar" class="btn btn-primary">Continuar</button>
                    <a class="btn btn-outline-secondary" href="listacontareceber.asp" role="button">Listar</a>
                  </div>
                  <input type="hidden" name="ispostback" value="3">
                  <% response.write("<input type='hidden' name='idp' value='" & idp & "'>") %>
                </form>
              <%
              End If
              if (postback = 2) and (idp = 0) then 
                %>
                <form action="inccontareceber.asp" method="post" name="form1" id="form1">
                  <div class="mb-3">
                    <label for="nomepessoa" class="form-label">Nome do Fornecedor</label>
                    <% 
                    If IsNull(fNome) then
                      Response.Write("<input type='text' class='form-control form-control-lg' id='nomepessoa' name='nomepessoa' value='" & fNome & "' maxlength='50' />") 
                    Else
                      Response.Write("<input type='text' class='form-control form-control-lg' id='nomepessoa' name='nomepessoa' value='" & fNome & "' maxlength='50' readonly />") 
                    End If
                    %>
                  </div>

                  <div class="mb-3">
                    <label for="cpf" class="form-label">CPF ou CNPJ</label>
                    <input type="tel" class="form-control form-control-lg" id="cpf" name="cpf" maxlength="14" placeholder="Somente n&uacute;meros" required />
                  </div>

                  <div class="mb-3">
                    <label for="telefone" class="form-label">Telefone</label>
                    <input type="text" class="form-control form-control-lg" id="telefone" name="telefone" maxlength="10" placeholder="Somente n&uacute;meros" />
                  </div>

                  <div class="mb-3">
                    <label for="celular" class="form-label">Celular</label>
                    <input type="text" class="form-control form-control-lg" id="celular" name="celular" maxlength="11" placeholder="Somente n&uacute;meros" />
                  </div>

                  <div class="d-grid gap-2 d-md-block">
                    <button name="Enviar" type="submit" id="enviar" class="btn btn-primary">Continuar</button>
                    <a class="btn btn-outline-secondary" href="listacontareceber.asp" role="button">Listar</a>
                  </div>
                  <input type="hidden" name="ispostback" value="2">
                  <input type="hidden" name="idp" value="0">
                  <input type="hidden" name="cadfor" value="1">

                </form>
              
                <% 
              End If 
              if (postback = 3) then

                Response.Write("<form class='row g-3' action='inccontareceber.asp' method='post' name='form1' id='form1'>")

                  Response.Write("<div class='mb-3'>")
                    Response.Write("<label for='nomepessoa' class='form-label'>Fornecedor</label>")
                    Response.Write("<input type='text' class='form-control form-control-lg' id='nomepessoa' name='nomepessoa' value='" & fNome & "' maxlength='50' readonly />")
                  Response.Write("</div>")
                  venc = CDate(primVenc)
                  dia = mid(venc, 1,2)
                  mes = mid(venc, 4,2)
                  ano = mid(venc,7,4)
                  For i = 1 To qParcelas Step 1
                    if i = 1 then
                      fvenc = mid(venc,7,4) & "-" & mid(venc, 4,2) & "-" & mid(venc, 1,2)
                      idVenc = "venc" & i
                      idVrParc = "parc" & i
                    Else
                      if (mesmoDia <> "on") then
                        venc = venc + diasParc
                        fvenc = mid(venc,7,4) & "-" & mid(venc, 4,2) & "-" & mid(venc, 1,2)
                      Else
                        If (diasParc = 30) Then
                          dia = mid(venc, 1,2)
                          mes = mes + 1
                          
                          If (mes > 12) Then
                            mes = 1
                            ano = ano + 1
                          End If
                          If ((dia > 30) and ((mes = 4) or (mes = 6) or (mes = 9) or (mes = 11))) Then
                            dia = 30
                          Else
                            If ((dia > 28) and (mes = 2)) Then
                              If (ano mod 4) = 0 Then
                                dia = 29
                              Else
                                dia = 28
                              End If
                            End If
                          End If
                          If ((mes < 10) and (Len(mes) < 2)) Then
                            mes = "0" & mes
                          End If
                          fvenc = ano & "-" & mes & "-" & dia
                        End If
                      End If
                      idVenc = "venc" & i
                      idVrParc = "parc" & i
                    End If
                    Response.Write("<div class='input-group mb-3'>")
                      Response.Write("<input type='date' class='form-control' id='" & idVenc & "' name='" & idVenc & "' value='" & fvenc & "' required />")
                      Response.Write("<input type='text' class='form-control' id='" & idvrParc & "' name='" & idVrParc & "' value=" & valorParc & " maxlength='20' required >")
                    Response.Write("</div>")
                  Next
                  Response.Write("<input type='hidden' name='idp' value='" & idp & "'>")
                  Response.Write("<input type='hidden' name='contades' value='" & fContaDes & "'>")
                  Response.Write("<input type='hidden' name='descricao' value='" & descricao & "'>")
                  Response.Write("<input type='hidden' name='nrdoc' value='" & numDoc & "'>")
                  Response.Write("<input type='hidden' name='dtdesc' value='" & dataEmissao & "'>")
                  Response.Write("<input type='hidden' name='qParc' value='" & qParcelas & "'>")
                  Response.Write("<div class='d-grid gap-2 d-md-block'>")
                    Response.Write("<button name='Enviar' type='submit' id='enviar' class='btn btn-primary'>Enviar</button>")
                    Response.Write("<a class='btn btn-outline-secondary' href='inicio.asp' role='button'>Voltar</a>")
                  Response.Write("</div>")
                  Response.Write("<input type='hidden' name='ispostback' value='1'>")
                Response.Write("</form>")
              End If
              if (postback = 1) then
                If (erronumero = 0) Then
                  response.write "<div class='alert alert-success' role='alert' style='text-align: center;'>"
                  response.write "Conta a Receber Cadastrada Com Sucesso!!"
                  response.write "</div>"
                  response.write "<div class='d-grid gap-2'>"
                  response.write "<a class='btn btn-primary' href='listacontareceber.asp' role='button'>Listar</a>"
                  response.write "</div>"
                end if 
              End If
              %>
              <div style="height: 5%;">&nbsp;</div>
            </div>
          </div>
        </div>
      </div>
    </div>
  <% else %>
    <div class="text-center mt-5 mb-5 jumbotron">
      <h2 style="padding-bottom: 2%;">Seu acesso expirou.</h2>
      <a class="btn btn-primary" href="index.asp" role="button">Acessar Novamente</a>
    </div>
  <% End if ' LoggedIn 
  %>
  <div class="clear"></div>
  <div class="container" style="background-color: darkgreen; height:50px; margin-top: 1%; vertical-align:middle;">
    <p style="color:#FFFFFF; font-size:12px;  text-align:center; line-height:40px;">&copy;2022 Workline Inform&aacute;tica. Todos os direitos reservados.</p>
  </div>
  <script src="https://cdn.jsdelivr.net/npm/bootstrap@5.2.2/dist/js/bootstrap.bundle.min.js" integrity="sha384-OERcA2EqjJCMA+/3y+gxIOqMEjwtxJY7qPCqsdltbNJuaOe923+mo//f6V8Qbsw3" crossorigin="anonymous"></script>
  <script>
    function valorOnly(evt) {
    evt = (evt) ? evt : event;
    var charCode = (evt.charCode) ? evt.charCode : ((evt.keyCode) ? evt.keyCode : ((evt.which) ? evt.which : 0));
    var retorno = true;
    if (charCode < 44 || charCode > 57) {
        retorno = false;
    }
    if (charCode == 45 && charCode == 47) {
        retorno = false;
    }
    return retorno;
    }
  </script>
</body>
</html>