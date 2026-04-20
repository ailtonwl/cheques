<% option explicit %>

<!DOCTYPE html>

<html>
<head>
  <meta charset="iso-8859-1" />
  <meta http-equiv="X-UA-Compatible" content="IE=edge">
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <meta name="description" content="" />
  <meta name="keywords" content="" />
  <meta name="author" content="por Ailton" />
  <link rel="icon" href="img/icon.png" type="image/x-icon" />
  <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.2.2/dist/css/bootstrap.min.css" rel="stylesheet" integrity="sha384-Zenh87qX5JnK2Jl0vWa8Ck2rdkQ2Bzep5IDxbcnCeuOxjzrPF/et3URy9Bv1WTRi" crossorigin="anonymous" />
  <link rel="stylesheet" href="css/estilo.css" />

  <!-- #INCLUDE FILE="setexclusivo.asp" -->

  <%
  Response.Write("<title>" & title & " | Filtrar Baixado</title>")
  LoggedIn = Session("loginID")
  iduscnx = Session("iducnx")
  Dim fAceUsu, iUsuFirst, iUsuLast, I, situacao, yContaDes, yStatus, legenda, vrTotal, url_siga, linhaPar, corFundo
  Dim yProcura, ispostback, strSqlInicio, strSqlFim, strSqlCondicao, yDtInicio, yDtFim, fDtInicio, fDtFim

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

    end if
    if fAceUsu = "S" then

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
    <div class="row">
      <div class="col-lg-12 col-md-12 col-sm-12 col-xs-12">
        <div class="card border-dark">
          <div class="card-header"><b>Filtrar Cheques Descontados</b></div>
          <div class="card-body">
            <% if contregistro > 0 then %>
              <form class="row g-3" action="chequesbaixados.asp" method="post" name="form1" id="form1">

                <div class="col-auto">
                  <label for="dtinicio" class="form-label">Data In&iacute;cio</label>
                  <% response.write("<input type='date' class='form-control form-control-lg' id='' name='dtinicio' value='" & fDtInicio & "'  />") %>
                </div>
                <div class="col-auto">
                  <label for="dtfim" class="form-label">Data Final</label>
                  <% response.write("<input type='date' class='form-control form-control-lg' id='' name='dtfim' value='" & fDtFim & "' />") %>
                </div>
                <div class="col-auto">
                  <label for="contades" class="form-label">Conta Corrente</label>
                  <select name="contades" id="contades" class="form-select form-select-lg mb-3" aria-label="">
                    <option value="0" selected></option>
                    <%
                    For I = iConFirst to iConLast
                      response.Write("<option value='" & dataConta(0,I) & "'>" & dataConta(1,I) & " - " & dataConta(2,I) & "</option>")
                    Next
                    %>
                  </select>
                </div>
                <div class="col-auto">
                  <label for="status" class="form-label">Status</label>
                  <select name="status" id="status" class="form-select form-select-lg mb-3" aria-label="">
                    <option value="B">Liberado</option>  <!-- B = Bom Para -->
                    <option value="L" selected>Baixado</option>  <!-- L = Liquidado -->
                  </select>
                </div>
                <div class="col-auto">
                  <label for="procura" class="form-label">Procurar</label>
                  <input type="text" class="form-control form-control-lg" id="procura" name="procura" maxlength="50" placeholder="Digite o texto" />
                </div>
                <div class="col-auto">
                  <button type="submit" class="btn btn-primary btn-lg">Listar</button>
                </div>
                <input type="hidden" name="ispostback" value="1">
              </form>
            <% else %>
              <div class="text-center mt-5 mb-5 jumbotron">
                <h5>Nenhum <code>Conta</code> registrada ainda. <br />Precisa cadastrar uma conta banc&atilde;ria.</h5>
              </div>
            <% end if %>
          </div>
        </div>
      </div>
    </div>
  </div>
    <% else %>
      <h2 style="text-align: center;">Acesso n&atilde;o permitido!</h2>
    <% End If 'Usuario permitido  %>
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
  <% End if  '  LoggedIn %>
  <div class="clear"></div>
  <div class="container" style="background-color: darkgreen; height:50px; margin-top: 1%; vertical-align:middle;">
    <p style="color:#FFFFFF; font-size:12px;  text-align:center; line-height:40px;">&copy;2022 Workline Inform&aacute;tica. Todos os direitos reservados.</p>
  </div>
</body>
</html>
