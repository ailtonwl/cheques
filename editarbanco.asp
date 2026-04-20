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
  <script>
    function toFinalNumberFormat(controlToCheck) {
        var enteredNumber = '' + controlToCheck.value;
        enteredNumber = enteredNumber.replace(/[^0-9\.]+/g, ''); // remove any non-numeric, non-period character
        controlToCheck.value = Number(enteredNumber).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }); 
        // Number(enteredNumber).toLocaleString('en'); // enteredNumber.toLocaleString('en-US', { style: 'currency', currency: 'USD' });
    }
  </script>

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
  Response.Write("<title>" & title & " | Editar Institui&ccedil;&atilde;o Financeira</title>")
  LoggedIn = Session("loginID")
  iduscnx = Session("iducnx")
  Dim fAceUsu, xAcao, vNomeBanco, vIdBanco, vCodBanco
  Dim idBanco, fAtivo, I, dataAtual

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
        dataSQL="SELECT * FROM BANCOS_02 where id_02 = " & xAcao & ";"
    
        dataRS.Open dataSQL, dConn, 1, 3
        contregistro = dataRS.recordcount
        if contregistro > 0 then
          data = dataRS.GetRows()
        End If
        dataRS.Close
        Set dataRS = Nothing

        vIdBanco = data(0,0)
        vCodBanco = data(1,0)
        vNomeBanco = data(2,0)
        fAtivo = replace(data(5,0), "'", "''")

      else

        fAtivo = replace(request.form("ativo"), "'", "''")
        if fAtivo = "on" then
          fAtivo = "S"
        else
          fAtivo = "N"
        end if

        dataAtual = date()

        ' vDataBom = CDate(Request.Form("dtbom"))
      
        Set dataRS = Server.CreateObject("ADODB.recordset")
        dataSQL="SELECT * FROM BANCOS_02 where id_02 = " & Request.Form("id") & ";"

        dataRS.Open dataSQL, dConn, 1, 3

        dataRS("CODBANCO_02") = Request.Form("codbanco")
        dataRS("NOMEBANCO_02") = Request.Form("nome")
        dataRS("DTALT_02") = date()
        dataRS("ATIVO_02") = fAtivo
  
        dataRS.Update
        dataRS.Close
        Set dataRS = Nothing
        dconn.close
        set dconn = nothing
        response.redirect("listabancos.asp")
              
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
          <a href="manutencao.asp" class="btn btn-outline-light btn-sm" style="line-height: 40px;">Voltar</a>
        </div>
      </div>
    </div>
  </div>
  <div class="container mt-5">
    <% if request.form("ispostback") = "" then %>
      <div class="row">
        <div class="col-lg-12 col-md-12 col-sm-12 col-xs-12">
          <div class="card border-dark">
            <div class="card-header"><b>Alterar Dados do Banco Registrado</b></div>
            <div class="card-body">
              <% if request.form("ispostback") = "" then %>
                
                <form action="editarbanco.asp" method="post" name="form1" id="form1">
                  <div class="mb-3">
                    <label for="codbanco" class="form-label">N&uacute;mero do Banco</label>
                    <% Response.Write("<input value='" & vCodBanco & "' type='text' class='form-control form-control-lg' id='codbanco' name='codbanco' maxlength='3' required />") %>
                  </div>
                  <div class="mb-3">
                    <label for="nome" class="form-label">Nome do Banco</label>
                    <% Response.Write("<input value='" & vNomeBanco & "' type='text' class='form-control form-control-lg' id='nome' name='nome' maxlength='80' placeholder='Nome da Ag&ecirc;ncia' required />") %>
                  </div>
                  <div class="input-group mb-3">
                    <% if fAtivo = "S" then
                      Response.Write("<input class='form-check-input' type='checkbox' id='ativo' name='ativo' checked>")
                    else
                      Response.Write("<input class='form-check-input' type='checkbox' id='ativo' name='ativo'>")
                    End If %>
                    <label class="form-check-label" for="ativo">&nbsp;&nbsp;Conta Ativa</label>
                  </div>
                  <input type="hidden" name="ispostback" value="1">
                  <% Response.write("<input type='hidden' name='id' value='" & xAcao & "'>") %>

                  <div class="d-grid gap-2 d-md-block">
                    <button name="Enviar" type="submit" id="enviar" class="btn btn-primary">Alterar</button>
                    <a class="btn btn-outline-secondary" href="listabancos.asp" role="button">Voltar</a>
                  </div>
                </form>

              <% else
                response.redirect("listaagencias.asp")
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