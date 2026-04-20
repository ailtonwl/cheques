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
  <link rel="stylesheet" href="css/estilo.css">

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
  Response.Write("<title>" & title & " | Baixar Descontado</title>")
  LoggedIn = Session("loginID")
  iduscnx = Session("iducnx")
  Dim fAceUsu, xAcao, dataAtual, vDataBom
  Dim fNomeBanco, fNomeConta, fNomePessoa, fNrAgencia, fNrCheque, fVrCheque, fDataBom, fDtBom, fDataDesconto, fAtivo, I

  ' PEGAR O NOME DA PESSOA LOGADA

  If LoggedIn <> "" Then
    fAceUsu = "N"

    Set dConn = Server.CreateObject("ADODB.Connection")
    dConn.Open "PROVIDER=MICROSOFT.JET.OLEDB.4.0;DATA SOURCE=" & database_path

    'close db just in case

    Set dataRS = Server.CreateObject("ADODB.recordset")
    dataSQL="SELECT Id_06, Nome_06, AceUsu_06 FROM Usuarios_06 where Ativo_06 = 'S' and id_06 = " & iduscnx & ";"

    dataRS.Open dataSQL, dConn, 1, 3
    contregistro = dataRS.recordcount
    if contregistro > 0 then
      data = dataRS.GetRows()
      Nome = data(1,0)
      fAceUsu = data(2,0)
      
      '	Data is retrieved so close all connections
      dataRS.Close
      Set dataRS = Nothing

      ' dconn.close
      ' set dconn = nothing
    end if

    if fAceUsu = "S" then

      if Request.Form("ispostback") = "" then

        xAcao = Request.QueryString("acao")
        if xAcao = "" then
          xAcao = 0
        End If
      
        Set dataRS = Server.CreateObject("ADODB.recordset")
        dataSQL="SELECT CHEQUES_01.*, NOMEBANCO_02, NOMECONTA_05, NOME_04 FROM CHEQUES_01, BANCOS_02, CONTA_05, PESSOAS_04 where BANCOS_02_ID_02 = ID_02 and CONTA_05_ID_05 = ID_05 and PESSOAS_04_ID_04 = ID_04 and ID_01 = " & xAcao & ";"

        dataRS.Open dataSQL, dConn, 1, 3
        contregistro = dataRS.recordcount

        fNomeBanco = dataRS("NOMEBANCO_02")
        fNomeConta = dataRS("NOMECONTA_05")
        fNomePessoa = dataRS("NOME_04")
        fNrAgencia = replace(dataRS("AGENCIA_01"), "'", "''")
        fNrCheque = replace(dataRS("NUMERO_01"), "'", "''")
        fVrCheque = replace(dataRS("VALOR_01"), "'", "''")
        fDataBom = replace(dataRS("DTBOMPARA_01"), "'", "''")
        fDataBom = mid(fDataBom, 1,2) & "-" & mid(fDataBom, 4,2) & "-" & mid(fDataBom,7,4)
        fDtBom = mid(fDataBom,7,4) & "-" & mid(fDataBom, 4,2) & "-" & mid(fDataBom, 1,2)
        fDataDesconto = replace(dataRS("DTDESCONTO_01"), "'", "''")
        fDataDesconto = mid(fDataDesconto, 1,2) & "-" & mid(fDataDesconto, 4,2) & "-" & mid(fDataDesconto,7,4)
        fAtivo = replace(dataRS("ATIVO_01"), "'", "''")

        dataRS.Close
        Set dataRS = Nothing
      else

        dataAtual = date()
        vDataBom = CDate(Request.Form("dtbaixa"))
      
        Set dataRS = Server.CreateObject("ADODB.recordset")
        dataSQL="SELECT * FROM CHEQUES_01 where id_01 = " & Request.Form("id") & ";"

        dataRS.Open dataSQL, dConn, 1, 3

        'if (vDataBom < dataAtual) and (dataRS("STATUS_01") <> "D") then
        '  dataRS("STATUS_01") = "L" 
        'else          
        '  dataRS("STATUS_01") = "B" 
        'End If
        'dataRS("DTBOMPARA_01") = Request.Form("dtbaixa")

        If (Request.Form("dtbaixa") <> "") Then
          dataRS("STATUS_01") = "L"
          dataRS("DTPAGTO_01") = Request.Form("dtbaixa")
        End If
  
        dataRS.Update
        dataRS.Close
        Set dataRS = Nothing
        dconn.close
        set dconn = nothing
        response.redirect("listacheques.asp")
              
      End If

      dconn.close
      set dconn = nothing

      %>
</head>
<body>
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
  <div class="container mt-5">
    <% if request.form("ispostback") = "" then %>
      <div class="row">
        <div class="col-lg-12 col-md-12 col-sm-12 col-xs-12">
          <div class="card border-dark">
            <div class="card-header"><b>Baixar Cheque Registrado</b></div>
            <div class="card-body">
              <% if request.form("ispostback") = "" then %>
                <div class="col-auto">
                <form class="row g-3" action="baixarcheques.asp" method="post" name="form1" id="form1">
                  <div class="col-auto">
                    <label for="pessoa" class="form-label">Emitente do Cheque</label>
                    <% Response.Write("<input class='form-control form-control-lg' type='text' value='" & fNomePessoa & "' id='pessoa' name='pessoa' disabled readonly>") %>                  
                  </div>
                  <div class="col-auto">
                    <label for="banco" class="form-label">Banco</label>
                    <% Response.Write("<input class='form-control form-control-lg' type='text' value='" & fNomeBanco & "' id='banco' name='banco' disabled readonly>") %>
                  </div>
                  <div class="col-auto">
                    <label for="conta" class="form-label">Nr. Ag&ecirc;encia</label>
                    <% Response.Write("<input class='form-control form-control-lg' type='text' value='" & fNrAgencia & "' id='conta' name='conta' disabled readonly>") %>             
                  </div>

                  <div class="col-auto">
                    <label for="nrcheque" class="form-label">N&uacute;mero do Cheque</label>
                    <% Response.Write("<input class='form-control form-control-lg' type='text' value='" & fNrCheque & "' id='nrcheque' name='nrcheque' disabled readonly>") %>                  
                  </div>

                  <div class="col-auto">
                    <label for="valor" class="form-label">Valor do Cheque</label>
                    <% Response.Write("<input class='form-control form-control-lg' type='text' value='" & "R$ " & FormatNumber(fVrCheque,2) & "' id='valor' name='valor' disabled readonly>") %>       
                  </div>
                  <div class="col-auto">
                    <label for="dtdesc" class="form-label">Data do Desconto</label>
                    <% Response.Write("<input class='form-control form-control-lg' type='text' value='" & fDataDesconto & "' id='dtdesc' name='dtdesc' disabled readonly>") %>
                  </div>
                  <div class="col-auto">
                    <label for="dtbom" class="form-label">Bom Para</label>
                    <% Response.Write("<input class='form-control form-control-lg' type='text' value='" & fDataBom & "' id='dtbom' name='dtbom' disabled readonly>") %>
                  </div>
                  <hr />
                  <div class="mb-3">
                    <label for="contades" class="form-label">Conta Desconto</label>
                    <% Response.Write("<input class='form-control form-control-lg' type='text' value='" & fNomeConta & "' id='contades' name='contades' disabled readonly>") %>
                  </div>
                  <div class="input-group mb-3">
                    <% if fAtivo = "S" then
                      Response.Write("<input class='form-check-input' type='checkbox' id='ativo' name='ativo' checked disabled readonly>")
                    else
                      Response.Write("<input class='form-check-input' type='checkbox' id='ativo' name='ativo' disabled readonly>")
                    End If %>
                    <label class="form-check-label" for="ativo">&nbsp;&nbsp;Cheque Ativo</label>
                  </div>
                  <div class="mb-3">
                    <label for="dtbaixa" class="form-label">Data da Baixa</label>
                    <% Response.Write("<input value='" & fDtBom & "' type='date' class='form-control form-control-lg' id='dtbaixa' name='dtbaixa' placeholder='dd-mm-aaaa' required />") %>
                  </div>

                  <input type="hidden" name="ispostback" value="1">
                  <% Response.write("<input type='hidden' name='id' value='" & xAcao & "'>") %>

                  <div class="d-grid gap-2 d-md-block">
                    <button name="Enviar" type="submit" id="enviar" class="btn btn-primary">Baixar</button>
                    <a class="btn btn-outline-secondary" href="listacheques.asp" role="button">Voltar</a>
                  </div>
                </form>

              <% else
                response.redirect("listausuarios.asp")
              end if %>
            </div>
          </div>
        </div>
      </div>
    <% end if %>
  </div>
      <% else %>
        <h2 style="text-align: center;">Acesso n&atilde;o permitido!</h2>
      <% End If %>
    <% else %>
  <div class="container" style="padding: 1%; background-color: darkgreen;">
    <div class="container text-left">
      <div class="row align-items-start">
        <div class="col">
          <img src="./img/des_logo_250.png" height="45px" />
          <span style="color: white; font-size: larger;margin-left: 2%;">Controle Banc&aacute;rio</span>
        </div>
      </div>
    </div>
  </div>
  <div class="text-center mt-5 mb-5 jumbotron">
    <h2 style="padding-bottom: 2%;">Seu acesso expirou.</h2>
    <a class="btn btn-primary" href="index.asp" role="button">Acessar Novamente</a>
  </div>
    <% End if %>
  <div class="clear"></div>
  <div class="container" style="background-color: darkgreen; height:50px; margin-top: 1%; vertical-align:middle;">
    <p style="color:#FFFFFF; font-size:12px;  text-align:center; line-height:40px;">&copy;2022 Workline Inform&aacute;tica. Todos os direitos reservados.</p>
  </div>
  
</body>
</html>