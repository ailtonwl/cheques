<!DOCTYPE html>
<html>

<head>
  <meta charset="iso-8859-1">
  <meta name="viewport"
        content="width=device-width, user-scalable=no, initial-scale=1.0, maximum-scale=1.0, minimum-scale=1.0">
  <meta http-equiv="X-UA-Compatible" content="ie=edge">
  <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.2.2/dist/css/bootstrap.min.css" rel="stylesheet" integrity="sha384-Zenh87qX5JnK2Jl0vWa8Ck2rdkQ2Bzep5IDxbcnCeuOxjzrPF/et3URy9Bv1WTRi" crossorigin="anonymous">
  <link rel="stylesheet" href="css/estilo.css">
  <!-- #INCLUDE FILE="setexclusivo.asp" -->
	<% 
  Response.Write("<title>" & title & " | Manuten&ccedil;&atilde;o de Cadastros</title>")
	LoggedIn = Session("loginID")
	iduscnx = Session("iducnx")
	Dim NomeUsu, fAceUsu

	' PEGAR O NOME DA PESSOA LOGADA

	If LoggedIn <> "" Then
		fAceUsu = "N"

		Set dConn = Server.CreateObject("ADODB.Connection")
		dConn.Open "PROVIDER=MICROSOFT.JET.OLEDB.4.0;DATA SOURCE=" & database_path

		'close db just in case

		Set dataRS = Server.CreateObject("ADODB.RecordSet")
		dataSQL="SELECT Id_06, Nome_06, AceUsu_06 FROM Usuarios_06 where Ativo_06 = 'S' and id_06 = " & iduscnx & ";"

		dataRS.Open dataSQL, dConn, 1, 3
		contregistro = dataRS.recordcount
		if contregistro > 0 then
			data = dataRS.GetRows()
			NomeUsu = data(1,0)
			fAceUsu = data(2,0)
			
			'	Data is retrieved so close all connections
			dataRS.Close
			Set dataRS = Nothing

			dconn.close
			set dconn = nothing
			'Setup for array usage
			'		iRecFirst   = LBound(data, 2)
			'		iRecLast    = UBound(data, 2)
		end if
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
    <div class="row mb-5">
      <div class="col-lg-4 col-md-4 col-sm-12 col-xs-12" style="padding-bottom: 1%;">
        <div class="card border-dark">
          <div class="card-header">Pessoas e Empresas</div>
          <div class="card-body">
            <p class="card-text">
              Mantenha as <code>Pessoas e Empresas</code> da empresa.
            </p>
          </div>
          <div class="card-footer text-end">
            <a href="cadpessoa.asp" class="btn btn-primary btn-sm">Cadastrar</a>
            <a href="listapessoas.asp" class="btn btn-secondary btn-sm">Listar</a>
          </div>
        </div>
      </div>
      <div class="col-lg-4 col-md-4 col-sm-12 col-xs-12" style="padding-bottom: 1%;">
        <div class="card border-dark">
          <div class="card-header">Contas Banc&aacute;rias</div>
          <div class="card-body">
            <p class="card-text">
              Mantenha as <code>Contas Banc&aacute;rias</code> da empresa.
            </p>
          </div>
          <div class="card-footer text-end">
            <a href="cadconta.asp"
              class="btn btn-primary btn-sm">
              Cadastrar
            </a>
            <a href="listacontas.asp"
              class="btn btn-secondary btn-sm">
              Listar
            </a>
          </div>
        </div>
      </div>
      <div class="col-lg-4 col-md-4 col-sm-12 col-xs-12" style="padding-bottom: 1%;">
        <div class="card border-dark">
          <div class="card-header">Ag&ecirc;ncias Banc&aacute;rias</div>
          <div class="card-body">
            <p class="card-text">
              Mantenha as <code>Ag&ecirc;ncias Banc&aacute;rias</code> da empresa.
            </p>
          </div>
          <div class="card-footer text-end">
            <a href="cadagencia.asp"
              class="btn btn-primary btn-sm">
              Cadastrar
            </a>
            <a href="listaagencias.asp"
              class="btn btn-secondary btn-sm">
              Listar
            </a>
          </div>
        </div>
      </div>
      <div class="col-lg-4 col-md-4 col-sm-12 col-xs-12" style="padding-bottom: 1%;">
        <div class="card border-dark">
          <div class="card-header">Bancos</div>
          <div class="card-body">
            <p class="card-text">
              Mantenha as <code>Institui&ccedil;&otilde;es Financeiras</code> da empresa.
            </p>
          </div>
          <div class="card-footer text-end">
            <a href="cadbanco.asp"
              class="btn btn-primary btn-sm">
              Cadastrar
            </a>
            <a href="listabancos.asp"
              class="btn btn-secondary btn-sm">
              Listar
            </a>
          </div>
        </div>
      </div>

      <div class="col-lg-4 col-md-4 col-sm-12 col-xs-12" style="padding-bottom: 1%;">
        <div class="card border-dark">
          <div class="card-header">Usu&aacute;rios</div>
          <div class="card-body">
            <p class="card-text">
              Mantenha as <code>Usu&aacute;rios</code> da empresa.
            </p>
          </div>
          <div class="card-footer text-end">
            <a href="cadusuario.asp" class="btn btn-primary btn-sm">
              Cadastrar
            </a>
            <a href="listausuarios.asp" class="btn btn-secondary btn-sm">
              Listar
            </a>
          </div>
        </div>
      </div>
    </div>
  </div>
  <div class="clear"></div>
  <div class="container" style="background-color: darkgreen; height:50px; margin-top: 1%; vertical-align:middle;">
    <p style="color:#FFFFFF; font-size:12px;  text-align:center; line-height:40px;">&copy;2022 Workline Inform&aacute;tica. Todos os direitos reservados.</p>
  </div>

  <script src="https://cdn.jsdelivr.net/npm/bootstrap@5.2.2/dist/js/bootstrap.bundle.min.js" integrity="sha384-OERcA2EqjJCMA+/3y+gxIOqMEjwtxJY7qPCqsdltbNJuaOe923+mo//f6V8Qbsw3" crossorigin="anonymous"></script>
</body>
    <%
    else
      response.redirect("http://www.workline.com.br/carlos/")
    end if ' loggedIn <> ""
    %>

</html>