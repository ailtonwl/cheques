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
  Response.Write("<title>" & title & " | Editar Pessoa</title>")
  LoggedIn = Session("loginID")
  iduscnx = Session("iducnx")
  Dim fAceUsu, iUsuFirst, iUsuLast, I, fAtivo, fNome, fFisJur, fTelefone, fCelular, fCpfCnpj, xAcao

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
        dataSQL="SELECT * FROM Pessoas_04 where id_04 = " & xAcao & ";"
    
        dataRS.Open dataSQL, dConn, 1, 3
        contregistro = dataRS.recordcount
        if contregistro > 0 then
          data = dataRS.GetRows()
        End If
        dataRS.Close
        Set dataRS = Nothing

        fFisJur = replace(data(1,0), "'", "''")
        fNome = replace(data(2,0), "'", "''")
        fCpfCnpj = replace(data(4,0), "'", "''")
        fAtivo = replace(data(5,0), "'", "''")
        fTelefone = data(8,0)
        fCelular = data(9,0)

      else

        fAceUsu = replace(request.form("aceusu"), "'", "''")
        if fAceUsu = "on" then
          fAceUsu = "S"
        else
          fAceUsu = "N"
        end if

        fAtivo = replace(request.form("ativo"), "'", "''")
        if fAtivo = "on" then
          fAtivo = "S"
        else
          fAtivo = "N"
        end if

        if len(fCpfCnpj) > 11 then
          fFisJur = "J"
        else
          fFisJur = "F"
        End If
       
        Set dataRS = Server.CreateObject("ADODB.recordset")
        dataSQL="SELECT * FROM Pessoas_04 where ID_04 = " & Request.Form("id") & ";"

        dataRS.Open dataSQL, dConn, 1, 3

        dataRS("FISJUR_04") = fFisJur
        dataRS("NOME_04") = Request.Form("nome")
        dataRS("CPFCNPJ_04") = Request.Form("cpfcnpj")
        dataRS("ATIVO_04") = fAtivo
        dataRS("DTALT_04") = date()
        dataRS("TELEFONE_04") = Request.Form("telefone")
        dataRS("CELULAR_04") = Request.Form("celular")
  
        dataRS.Update
        dataRS.Close
        Set dataRS = Nothing
        dconn.close
        set dconn = nothing
        response.redirect("listapessoas.asp")
              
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
    <div class="row">
      <div class="col-lg-12 col-md-12 col-sm-12 col-xs-12">
        <div class="card border-dark">
          <div class="card-header"><b>Alterar Pessoa Registrada</b></div>
          <div class="card-body">
            <% if request.form("ispostback") <> 1 then %>
              
              <form action="editarpessoa.asp" method="post" name="form1" id="form1">
                <div class="mb-3">
                  <label for="nome" class="form-label">Nome Completo</label>
                  <% Response.Write("<input value='" & fNome & "' type='text' class='form-control form-control-lg' id='nome' name='nome' maxlength='50' placeholder='Nome Completo' required />") %>
                </div>

                <div class="mb-3">
                  <label for="cpfcnpj" class="form-label">CPF ou CNPJ</label>
                  <% Response.Write("<input value='" & fCpfCnpj & "' type='text' class='form-control form-control-lg' id='cpfcnpj' name='cpfcnpj' maxlength='14' placeholder='Somente N&uacute;meros' required />") %>
                </div>

                <div class="mb-3">
                  <label for="telefone" class="form-label">Telefone</label>
                  <% Response.Write("<input value='" & fTelefone & "' type='text' class='form-control form-control-lg' id='telefone' name='telefone' maxlength='10' placeholder='1212341234' />") %>
                </div>

                <div class="mb-3">
                  <label for="celular" class="form-label">Celular</label>
                  <% Response.Write("<input value='" & fCelular & "' type='text' class='form-control form-control-lg' id='celular' name='celular' maxlength='11' placeholder='12123451234' />") %>
                </div>

                <div class="input-group mb-3">
                  <% if fAtivo = "S" then
                    Response.Write("<input class='form-check-input' type='checkbox' id='ativo' name='ativo' checked>")
                  else
                    Response.Write("<input class='form-check-input' type='checkbox' id='ativo' name='ativo'>")
                  End If %>
                  <label class="form-check-label" for="ativo">&nbsp;&nbsp;Usu&aacute;rio Ativo</label>
                </div>
                <input type="hidden" name="ispostback" value="1">
                <% Response.write("<input type='hidden' name='id' value='" & xAcao & "'>") %>

                <div class="d-grid gap-2 d-md-block">
                  <button name="Enviar" type="submit" id="enviar" class="btn btn-primary">Alterar</button>
                  <a class="btn btn-outline-secondary" href="listapessoas.asp" role="button">Voltar</a>
                </div>
              </form>

            <% else
              response.redirect("listausuarios.asp")
            end if %>
          </div>
        </div>
      </div>
    </div>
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