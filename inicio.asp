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
  Response.Write("<title>" & title & "</title>")
	LoggedIn = Session("loginID")
	iduscnx = Session("iducnx")
	Dim NomeUsu, fAceUsu

	' PEGAR O NOME DA PESSOA LOGADA

  'Response.Write("<br />loggedin: " & loggedin)
  'Response.End

	If LoggedIn <> "" Then
		fAceUsu = "N"

		Set dConn = Server.CreateObject("ADODB.Connection")
		dConn.Open "PROVIDER=MICROSOFT.JET.OLEDB.4.0;DATA SOURCE=" & database_path

		'close db just in case

		Set dataRS = Server.CreateObject("ADODB.RecordSet")
		dataSQL="SELECT Id_06, Nome_06, AceUsu_06, Login_06 FROM Usuarios_06 where Ativo_06 = 'S' and id_06 = " & iduscnx & ";"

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
  End If
  If (fAceUsu = "S") Then
		%>
</head>
<body>
  <div class="container" style="padding: 1%; background-color: darkgreen;">
    <div class="container text-left">
      <div class="row align-items-start">
        <div class="col-8">
          <img src="./img/des_logo_250.png" height="45px" />
          <span style="color: white; font-size: larger;margin-left: 2%;"><% Response.Write(title) %></span>
        </div>
        <div class="col-4" style="text-align: right;">
          <a href="logout.asp" class="btn btn-outline-light btn-sm" style="line-height: 40px;">Sair</a>
        </div>
      </div>
    </div>
  </div>
  <div class="container mt-5">
    <div class="row mb-5">
      <div class="col-lg-4 col-md-4 col-sm-12 col-xs-12" style="padding-bottom: 1%;">
        <div class="card border-dark">
          <div class="card-header">Cheques Pr&eacute;-datados</div>
          <div class="card-body">
            <p class="card-text">
                Controles, e Manuten&ccedil;&otilde;es dos <code>Cheques Pr&eacute-datados</code> da empresa.
            </p>
          </div>
          <div class="card-footer text-end">
            <a href="incchequepre.asp"
              class="btn btn-primary btn-sm">
              Cadastrar
            </a>
            <a href="listachequespre.asp"
              class="btn btn-secondary btn-sm">
              Listar
            </a>
          </div>
        </div>
      </div>
      <div class="col-lg-4 col-md-4 col-sm-12 col-xs-12" style="padding-bottom: 1%;">
        <div class="card border-dark">
          <div class="card-header">Cheques Descontados</div>
          <div class="card-body">
            <p class="card-text">
                Controles, Estat&iacute;sticas de disponibilidade de carteira e Manuten&ccedil;&otilde;es dos <code>Cheques</code> da empresa.
            </p>
          </div>
          <div class="card-footer text-end">
            <a href="inccheque.asp"
              class="btn btn-primary btn-sm">
              Cadastrar
            </a>
            <a href="estlimite.asp"
              class="btn btn-info btn-sm">
              Estat&iacute;stica
            </a>
            <a href="chequesbaixados.asp"
              class="btn btn-warning btn-sm">
              Baixados
            </a>
            <a href="listacheques.asp"
              class="btn btn-secondary btn-sm">
              Listar
            </a>
          </div>
        </div>
      </div>
      <div class="col-lg-4 col-md-4 col-sm-12 col-xs-12" style="padding-bottom: 1%;">
        <div class="card border-dark">
          <div class="card-header">Contas a Pagar</div>
          <div class="card-body">
            <p class="card-text">
              Controle e Manuten&ccedil;&atilde;o de <code>Contas a Pagar</code> da empresa.
            </p>
          </div>
          <div class="card-footer text-end">
            <a href="inccontapagar.asp"
              class="btn btn-primary btn-sm">
              Cadastrar
            </a>
            <a href="listacontapagar.asp"
              class="btn btn-secondary btn-sm">
              Listar
            </a>
          </div>
        </div>
      </div>
      <div class="col-lg-4 col-md-4 col-sm-12 col-xs-12" style="padding-bottom: 1%;">
        <div class="card border-dark">
          <div class="card-header">Contas a Receber</div>
          <div class="card-body">
            <p class="card-text">
              Controle e Manuten&ccedil;&atilde;o de <code>Contas a Receber</code> da empresa.
            </p>
          </div>
          <div class="card-footer text-end">
            <a href="inccontareceber.asp"
              class="btn btn-primary btn-sm">
              Cadastrar
            </a>
            <a href="listacontareceber.asp"
              class="btn btn-secondary btn-sm">
              Listar
            </a>
          </div>
        </div>
      </div>
      <div class="col-lg-4 col-md-4 col-sm-12 col-xs-12" style="padding-bottom: 1%;">
        <div class="card border-dark">
          <div class="card-header">Agenda Financeira</div>
          <div class="card-body">
            <p class="card-text">
              Consulte a <code>Agenda Financeira</code> da empresa por dia, semana, m&ecirc;s ou per&iacute;odo.
            </p>
          </div>
          <div class="card-footer text-end">
            <a href="agenda.asp" class="btn btn-primary btn-sm">Acessar Agenda</a>
          </div>
        </div>
      </div>
      <div class="col-lg-4 col-md-4 col-sm-12 col-xs-12" style="padding-bottom: 1%;">
        <div class="card border-dark">
          <div class="card-header">Manuten&ccedil;&atilde;o de Cadastros</div>
          <div class="card-body">
            <p class="card-text">
              Cadastros de&nbsp;<code>Pessoas e Empresas, Contas Banc&aacute;rias, Ag&ecirc;ncias, Bancos e Usu&aacute;rios</code> da empresa.
            </p>
          </div>
          <div class="card-footer text-end">
            <a href="manutencao.asp" class="btn btn-primary btn-sm">Acessar Cadastros</a>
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
