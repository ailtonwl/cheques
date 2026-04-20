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
  Response.Write("<title>" & title & " | Limite de Desconto</title>")
  LoggedIn = Session("loginID")
  iduscnx = Session("iducnx")
  Dim fAceUsu, iUsuFirst, iUsuLast, I, restante, utilizado, situacao, dataAtual, dataConsulta, xLabels, xChartData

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
    if (fAceUsu = "S") then

      ' selecionar os registros referente a conta selecionada
      Set dataRS = Server.CreateObject("ADODB.recordset")
      StrSQL = "SELECT NOMECONTA_05, LIMITE_05, Sum(VALOR_01) AS Total FROM CONTA_05, CHEQUES_01 WHERE STATUS_01 = 'B' and ID_05 = CONTA_05_ID_05 and ATIVO_01 = 'S' GROUP BY NOMECONTA_05, LIMITE_05;"

      dataRS.Open StrSQL, dConn, 1, 3

      contregistro = dataRS.recordcount
      if contregistro > 0 then
        data = dataRS.GetRows()
        iUsuFirst = LBound(data, 2)
        iUsuLast  = UBound(data, 2)
      else
        erronumero = 1
      End If

      dataRS.Close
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
    <div class="row">
      <div class="col-lg-12 col-md-12 col-sm-12 col-xs-12">
        <div class="card border-dark">
          <div class="card-header"><b>Lista de Limites de Descontos</b></div>
          <div class="card-body">
            <% if contregistro > 0 then 
              if erronumero = 0 then
                %>
                <table class="table table-sm table-light table-striped table-hover align-top">
                  <thead>
                    <tr>
                        <th scope="col">Conta</th>
                        <th scope="col" style="text-align: right;">Limite</th>
                        <th scope="col" style="text-align: right;">Restante</th>
                    </tr>
                  </thead>
                  <tbody>
                    <%
                    xLabels = ""
                    xChartData = ""
                    For I = iUsuFirst to iUsuLast
                      restante = data(1,I) - data(2,I)
                      utilizado = data(1,I) - restante
                      %>
                      <tr>
                        <%
                          Response.Write("<td>" & data(0,I) & "</td>")
                          Response.Write("<td style='text-align: right;'>" & FormatCurrency(data(1,I),2) & "</td>")
                          Response.Write("<td style='text-align: right;'>" & FormatCurrency(restante,2) & "</td>")
                          xLabels = xLabels & "'" &  data(0,I) & "'," 
                          restante = replace(restante, ",", ".")
                          xChartData = xChartData & "'" &  restante & "'," 
                        %>
                      </tr>
                    <% Next %>
                  </tbody>
                </table>
                <%
                  xChartData = "[" & xChartData & "],"
                  xLabels = "[" & xLabels & "],"
                %>
                <div class="col-lg-4 col-md-4 col-sm-12 col-xs-12" style="padding-bottom: 1%;"></div>
                  <div class="card border-dark" style="height: 100%; width: 100%;">
                    <canvas id="chart"></canvas>
                  </div>
                </div>
                <script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/2.7.2/Chart.js"></script>
                <script>
                  const ctx = document.getElementById("chart").getContext('2d');
                  const myChart = new Chart(ctx, {
                    type: 'pie',
                    data: {
                      labels: <% response.write(xLabels) %>
                      
                      datasets: [{
                        label: 'Limite de Desconto',
                        backgroundColor: ["#0c3a9f", "#2ECC40",
                          "#FF851B", "#7FDBFF", "#B10DC9", "#FFDC00",
                          "#001f3f", "#39CCCC", "#01FF70", "#85144b",
                          "#F012BE", "#3D9970", "#111111", "#AAAAAA", "#0074D9"],
                        borderColor: 'rgb(200, 200, 200)',
                        data: <% response.write(xChartData) %>
                      }]
                    },
                  });
                </script>
                <%
              else
                response.write "<div class='alert alert-warning' role='alert' style='text-align: center;'>"
                  response.write infoerro
                response.write "</div>"
              End If
            else %>
              <div class="text-center mt-5 mb-5 jumbotron">
                <h5>Nenhum <code>Cheque</code> registrado ainda.</h5>
              </div>
            <% end if %>
            <div class="text-end" style="padding: 1%;">
              <a href="listacheques.asp" class="btn btn-primary btn-sm">Listar Cheques</a>
              <a class="btn btn-outline-secondary btn-sm" href="inicio.asp" role="button">Voltar</a>
            </div>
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