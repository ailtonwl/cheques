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
  </script>

  <%
  Response.Write("<title>" & title & " | Inclus&atilde;o Descontado</title>")
  LoggedIn = Session("loginID")

  If LoggedIn <> "" Then

    '============IF IS A POST BACK============
    DIM fLogin, fNome, fFisJur, fTelefone, fCelular, I, fNrCheque, fBanco, fAgencia, fConta, fValor, fContaDes
    Dim iPesFirst, iPesLast, qErro
    
    erronumero = 0
    qErro = 0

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

      ' CARREGANDO OS BANCOS CADASTRADOS

      Set dataRS = Server.CreateObject("ADODB.recordset")
      StrSQL = "SELECT ID_02, CODBANCO_02, NOMEBANCO_02 FROM BANCOS_02 WHERE ATIVO_02 = 'S';"

      dataRS.Open StrSQL, dConn, 1, 3

      contregistro = dataRS.recordcount
      if contregistro > 0 then
        dataBanco = dataRS.GetRows()
        iBanFirst = LBound(dataBanco, 2)
        iBanLast  = UBound(dataBanco, 2)
      End If

      dataRS.Close
      Set dataRS = Nothing

      if contregistro < 1 then
        response.write "Nao e possivel cadastrar cheque sem nenhum banco cadastrado."
        response.end
      end if

      ' CARREGANDO AS CONTAS CADASTRADOS
      
      Set dataRS = Server.CreateObject("ADODB.recordset")
      StrSQL = "SELECT ID_05, NRCONTA_05, NOMECONTA_05 FROM CONTA_05 WHERE ATIVO_05 = 'S';"

      dataRS.Open StrSQL, dConn, 1, 3

      contregistro = dataRS.recordcount
      if contregistro > 0 then
        dataConta = dataRS.GetRows()
        iConFirst = LBound(dataConta, 2)
        iConLast  = UBound(dataConta, 2)
      End If

      dataRS.Close
      Set dataRS = Nothing

      if contregistro < 1 then
        response.write "Nao e possivel cadastrar cheque sem nenhuma conta cadastrada."
        response.end
      end if

      dconn.close
      set dconn = nothing

    End If

    if postback = 1 then
      
      Set dConn = Server.CreateObject("ADODB.Connection")
      dConn.Open "PROVIDER=MICROSOFT.JET.OLEDB.4.0;DATA SOURCE=" & database_path

      ' SE A PESSOA NÃO TIVER CADASTRADA ENTÃO INSERE NO CADASTRO DE PESSOAS
      fCpf = replace(request.form("cpfx"), "'", "''")
      idp = request.form("idpzero")

      if idp = 0 then
        fNome = request.form("Nome")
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
      End If
      dconn.close
      set dconn = nothing

      ' PESQUISANDO A PESSOA NA TABELA PESSOAS_04 PARA PEGAR A SUA ID

      Set dConn = Server.CreateObject("ADODB.Connection")
      dConn.Open "PROVIDER=MICROSOFT.JET.OLEDB.4.0;DATA SOURCE=" & database_path

      ' fCpf = replace(request.form("cpf"), "'", "''")
      Set dataRS = Server.CreateObject("ADODB.recordset")
      StrSQL = "SELECT ID_04 FROM PESSOAS_04 WHERE CPFCNPJ_04 = '" & fCpf & "';"
      dataRS.Open StrSQL, dConn, 1, 3

      contregistro = dataRS.recordcount
      if contregistro > 0 then
        dataPes = dataRS.GetRows()
        idp = dataPes(0,0)
      End If

      dataRS.Close
      Set dataRS = Nothing

      ' INSERINDO O CHEQUE NA TABELA CHEQUES_01

      fNrCheque = replace(request.form("nrcheque"), "'", "''")
      fBanco = request.form("banco")
      fAgencia = replace(request.form("agencia"), "'", "''")
      fConta = replace(request.form("conta"), "'", "''")
      fContaDes = request.form("contades")
      fValor = corrigeValor(request.form("valor"))

      Set dataRS = Server.CreateObject("ADODB.recordset")
      StrSQL = "CHEQUES_01"
      dataRS.Open StrSQL, dConn, 1, 3
      dataRS.AddNew

      dataRS("PESSOAS_04_ID_04") = idp
      dataRS("BANCOS_02_ID_02") = fBanco
      dataRS("CONTA_05_ID_05") = fContaDes
      dataRS("NUMERO_01") = fNrCheque
      dataRS("AGENCIA_01") = fAgencia
      dataRS("ATIVO_01") = "S"
      dataRS("NRCONTA_01") = fConta
      dataRS("VALOR_01") = cDbl(fValor)
      dataRS("DTINC_01") = date()
      dataRS("DTBOMPARA_01") = request.form("dtbom")
      dataRS("DTDESCONTO_01") = request.form("dtdesc")
      dataRS("STATUS_01") = "B"

      dataRS.Update
      dataRS.Close
      Set dataRS = Nothing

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
              <h5 class="card-title">Inclus&atilde;o de Cheque</h5>
              <p class="card-text">Complete o formul&aacute;rio abaixo para cadastrar um novo <code>Cheque</code>.</p>
              <% 
              if (postback = "") then
                ' idp = 0 
                %>
                <form class="row g-3" action="inccheque.asp" method="post" name="form1" id="form1">
                  <div class="mb-3">
                    <label for="idpessoa" class="form-label">Selecione o Emitente</label>
                    <select name="idpessoa" id="idpessoa" class="form-select form-select-lg mb-3" aria-label="">
                      <option value="0">NOVO EMITENTE</option>
                      <% 
                      For I = iPesFirst to iPesLast 
                        response.Write("<option value='" & dataPes(0,I) & "'>" & dataPes(1,I) & "</option>")
                      Next 
                      %>
                    </select>
                  </div>
                  <div class="d-grid gap-2 d-md-block">
                    <button name="Enviar" type="submit" id="enviar" class="btn btn-primary">Avan&ccedil;ar</button>
                    <a class="btn btn-outline-secondary" href="listacheques.asp" role="button">Listar</a>
                  </div>
                  <input type="hidden" name="ispostback" value="2">
                </form>
                <% 
              End If 
              if (postback = 2) and (idp = 0) then 
                %>
                <form action="inccheque.asp" method="post" name="form1" id="form1">
                  <div class="mb-3">
                    <label for="nomepessoa" class="form-label">Nome do Emitente</label>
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
                    <a class="btn btn-outline-secondary" href="inicio.asp" role="button">Voltar</a>
                  </div>
                  <input type="hidden" name="ispostback" value="2">
                  <input type="hidden" name="idp" value="0">
                  <input type="hidden" name="cadfor" value="1">
                </form>
              
                <% 
              End If 
              if (postback = 2) and (idp <> 0) then 
              
                Response.Write("<p>CPF/CNPJ: " & fCpf & " - NOME: " & fNome & "</p>") 
                %>
                <hr />
                <form class="row g-3" action="inccheque.asp" method="post" name="form1" id="form1">
                  <div class="row">
                    <div class="col-12" style="background-color: #a9f694; margin-left: 1%;">
                      Dados sobre o cheque
                    </div>
                  </div>

                  <div class="mb-3">
                    <label for="banco" class="form-label">Banco</label>
                    <select name="banco" id="banco" class="form-select form-select-lg mb-3" aria-label="">
                      <option selected>Selecione o banco</option>
                      <% 
                      For I = iBanFirst to iBanLast 
                        response.Write("<option value='" & dataBanco(0,I) & "'>" & dataBanco(1,I) & " - " & dataBanco(2,I) & "</option>")
                      Next 
                      %>
                    </select>
                  </div>

                  <div class="mb-3">
                    <label for="agencia" class="form-label">Agencia</label>
                    <input type="text" class="form-control form-control-lg" id="agencia" name="agencia" maxlength="4" placeholder="1234" />
                  </div>

                  <div class="mb-3">
                    <label for="conta" class="form-label">N&uacute;mero da Conta</label>
                    <input type="text" class="form-control form-control-lg" id="conta" name="conta" maxlength="11" />
                  </div>

                  <div class="mb-3">
                    <label for="nrcheque" class="form-label">N&uacute;mero do Cheque</label>
                    <input type="text" class="form-control form-control-lg" id="nrcheque" name="nrcheque" maxlength="15" />
                  </div>

                  <div class="mb-3">
                    <label for="valor" class="form-label">Valor do Cheque</label>
                    <input type="text" class="form-control form-control-lg" id="valor" name="valor" maxlength="20" onkeypress='return valorOnly(event);' />
                  </div>
                  <div class="row">
                    <div class="mb-3" style="background-color: #a9f694; margin: 1%;">
                      Dados sobre o desconto
                    </div>
                  </div>
                  <div class="mb-3">
                    <label for="dtdesc" class="form-label">Data do Desconto</label>
                    <input type="date" class="form-control form-control-lg" id="dtdesc" name="dtdesc" placeholder="dd-mm-yyyy" value="" min="1997-01-01" max="2030-12-31">
                  </div>
                  <div class="mb-3">
                    <label for="dtbom" class="form-label">Bom Para</label>
                    <input type="date" class="form-control form-control-lg" id="dtbom" name="dtbom" placeholder="dd-mm-yyyy" value="" min="1997-01-01" max="2030-12-31">
                  </div>
                  <div class="mb-3">
                    <label for="contades" class="form-label">conta</label>
                    <select name="contades" id="contades" class="form-select form-select-lg mb-3" aria-label="">
                      <option selected>Selecione a conta desconto</option>
                      <% 
                      For I = iConFirst to iConLast 
                        response.Write("<option value='" & dataConta(0,I) & "'>" & dataConta(1,I) & " - " & dataConta(2,I) & "</option>")
                      Next 
                      %>
                    </select>
                  </div>

                  <div class="d-grid gap-2 d-md-block">
                    <button name="Enviar" type="submit" id="enviar" class="btn btn-primary">Enviar</button>
                    <a class="btn btn-outline-secondary" href="inicio.asp" role="button">Voltar</a>
                  </div>
                  <input type="hidden" name="ispostback" value="1">
                  <% response.write("<input type='hidden' name='idpzero' value='" & idp & "'>") %>
                  <% response.write("<input type='hidden' name='cpfx' value='" & fCpf & "'>") %>

                </form>
                <% 
              End If ' ispostback <> 1 
              if (postback = 1) then
                if (erronumero <> 0) then
                  response.write "<div class='alert alert-warning' role='alert' style='text-align: center;'>"
                  response.write infoerro
                  response.write "</div>"
                else
                  response.write "<div class='alert alert-success' role='alert' style='text-align: center;'>"
                  response.write "Cheque Cadastrado Com Sucesso!!"
                  response.write "</div>"
                  response.write "<div class='d-grid gap-2'>"
                  response.write "<a class='btn btn-primary' href='listacheques.asp' role='button'>Continuar</a>"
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