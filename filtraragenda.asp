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
  Response.Write("<title>" & title & " | Filtrar Agenda Financeira</title>")
  LoggedIn = Session("loginID")
  iduscnx = Session("iducnx")
  Dim fAceUsu, iUsuFirst, iUsuLast, I, situacao, yContaDes, yStatus, legenda, tipoFiltro, fDia, dDia, diaSemana
  Dim yProcura, ispostback, strSqlInicio, strSqlFim, strSqlCondicao, yDtInicio, yDtFim, fDtInicio, fDtFim
  Dim dia, mes, ano
  Dim aAddMonth(1)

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
      dDia = Date
      fDia = mid(dDia,7,4) & "-" & mid(dDia, 4,2) & "-" & mid(dDia, 1,2)
      if Request.QueryString("acao") = "diaria" then
        tipoFiltro = "Di&aacute;ria"
      Else
        if Request.QueryString("acao") = "semanal" then
          tipoFiltro = "Semanal"
          if Request.QueryString("altera") <> "" then
            If Request.QueryString("altera") = "proxima" then
              fDtInicio = Request.QueryString("di")
              fDtInicio = addDays(fDtInicio, 7)
              'fDtInicio = mid(fDtInicio,7,4) & "-" & mid(fDtInicio, 4,2) & "-" & mid(fDtInicio, 1,2)
              fDtFim = Request.QueryString("df")
              fDtFim = addDays(fDtFim, 7)
              'fDtFim = mid(fDtFim,7,4) & "-" & mid(fDtFim, 4,2) & "-" & mid(fDtFim, 1,2)
            Else
              If Request.QueryString("altera") = "anterior" then
                fDtInicio = Request.QueryString("di")
                fDtInicio = addDays(fDtInicio, -7)
                'fDtInicio = mid(fDtInicio,7,4) & "-" & mid(fDtInicio, 4,2) & "-" & mid(fDtInicio, 1,2)
                fDtFim = Request.QueryString("df")
                fDtFim = addDays(fDtFim, -7)
                'fDtFim = mid(fDtFim,7,4) & "-" & mid(fDtFim, 4,2) & "-" & mid(fDtFim, 1,2)
              End If
            End If
            'Response.End
          Else
            if Request.QueryString("di") <> "" then
              fDtInicio = Request.QueryString("di")
              fDtFim = Request.QueryString("df")
            Else
              diaSemana = Weekday(fDia)
              fDtInicio = dDia + 1 - diaSemana
              fDtInicio = mid(fDtInicio,7,4) & "-" & mid(fDtInicio, 4,2) & "-" & mid(fDtInicio, 1,2)
              fDtFim = dDia - diaSemana + 7
              fDtFim = mid(fDtFim,7,4) & "-" & mid(fDtFim, 4,2) & "-" & mid(fDtFim, 1,2)
            End If
          End If
        Else
          if Request.QueryString("acao") = "mensal" then
            tipoFiltro = "Mensal"
            fDtInicio = Request.QueryString("di")
            If (fDtInicio = "") Then
              fDtInicio = fDia
            End If
            If (Request.QueryString("altera") = "proxima") then
              fDtInicio = addMonthFirst(fDtInicio,1)
            Else
              If (Request.QueryString("altera") = "anterior") Then
                fDtInicio = addMonthFirst(fDtInicio,-1)
              Else
                fDtInicio = addMonthFirst(fDtInicio,0)
              End If
            End If
            fDtFim = addMonthLast(fDtInicio,0)
          Else
            if Request.QueryString("acao") = "periodo" then
              tipoFiltro = "Per&iacute;odo"
              if Request.QueryString("di") <> "" then
                fDtInicio = Request.QueryString("di")
                fDtFim = Request.QueryString("df")
              Else
                fDtInicio = dDia
                fDtInicio = mid(fDtInicio,7,4) & "-" & mid(fDtInicio, 4,2) & "-" & mid(fDtInicio, 1,2)
                fDtFim = dDia + 10
                fDtFim = mid(fDtFim,7,4) & "-" & mid(fDtFim, 4,2) & "-" & mid(fDtFim, 1,2)
              End If
            Else
              tipoFiltro = "Data N&atilde;o Identificada"
            End If
          End If
        End If
      End If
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
          <% Response.Write("<div class='card-header'><b>Filtrar Agenda " & tipoFiltro & "</b></div>") %>
          <div class="card-body">
            <form class="row g-3" action="agenda.asp" method="post" name="form1" id="form1">
              <% if Request.QueryString("acao") = "diaria" then %>
                <div class="col-auto">
                  <% response.write("<input type='date' class='form-control form-control-lg' id='dia' name='dia' value='" & fDia & "' />") %>
                </div>
                <div class="col-auto">
                  <button type="submit" class="btn btn-primary btn-lg">Ver Agenda</button>
                </div>
                <input type="hidden" name="ispostback" value="dia">
              <% Else
                if Request.QueryString("acao") = "semanal" then %>
                  <div class="col-auto">
                    <label for="dtinicio" class="form-label">Data In&iacute;cio</label>
                    <% response.write("<input type='date' class='form-control' id='' name='dtinicio' value='" & fDtInicio & "' readonly />") %>
                  </div>
                  <div class="col-auto">
                    <label for="dtfim" class="form-label">Data Final</label>
                    <% response.write("<input type='date' class='form-control' id='' name='dtfim' value='" & fDtFim & "' readonly />") %>
                  </div>
                  <div class="w-100"></div>
                  <div class="col-auto">
                    <% Response.Write("<a class='btn btn-outline-secondary' href='filtraragenda.asp?acao=semanal&altera=anterior&di=" & fDtInicio & "&df=" & fDtFim & "' role='button'>Anterior</a>") %>
                  </div>
                  <div class="col-auto">
                    <% Response.Write("<a class='btn btn-outline-secondary' href='filtraragenda.asp?acao=semanal&altera=proxima&di=" & fDtInicio & "&df=" & fDtFim & "' role='button'>Pr&oacute;xima</a>") %>
                  </div>

                  <div class="col-auto">
                    <button type="submit" class="btn btn-primary">Ver Agenda</button>
                  </div>
                  <input type="hidden" name="ispostback" value="semana">
                <% Else
                  if Request.QueryString("acao") = "mensal" then %>
                    <div class="col-auto">
                      <label for="dtinicio" class="form-label">Data In&iacute;cio</label>
                      <% response.write("<input type='date' class='form-control form-control-lg' id='dtinicio' name='dtinicio' value='" & fDtInicio & "'  />") %>
                    </div>
                    <div class="col-auto">
                      <label for="dtfim" class="form-label">Data Final</label>
                      <% response.write("<input type='date' class='form-control form-control-lg' id='dtfim' name='dtfim' value='" & fDtFim & "' />") %>
                    </div>
                    <div class="w-100"></div>
                    <div class="col-auto">
                      <% Response.Write("<a class='btn btn-outline-secondary' href='filtraragenda.asp?acao=mensal&altera=anterior&di=" & fDtInicio & "&df=" & fDtFim & "' role='button'>Anterior</a>") %>
                    </div>
                    <div class="col-auto">
                      <% Response.Write("<a class='btn btn-outline-secondary' href='filtraragenda.asp?acao=mensal&altera=proxima&di=" & fDtInicio & "&df=" & fDtFim & "' role='button'>Pr&oacute;ximo</a>") %>
                    </div>
                    <div class="col-auto">
                      <button type="submit" class="btn btn-primary">Ver Agenda</button>
                    </div>
                    <input type="hidden" name="ispostback" value="mes">
                  <% Else
                    If (Request.QueryString("acao") = "periodo") Then %>
                    <div class="col-auto">
                      <label for="dtinicio" class="form-label">Data In&iacute;cio</label>
                      <% response.write("<input type='date' class='form-control form-control-lg' id='dtinicio' name='dtinicio' value='" & fDtInicio & "'  />") %>
                    </div>
                    <div class="col-auto">
                      <label for="dtfim" class="form-label">Data Final</label>
                      <% response.write("<input type='date' class='form-control form-control-lg' id='dtfim' name='dtfim' value='" & fDtFim & "' />") %>
                    </div>
                    <div class="w-100"></div>
                      <div class="col-auto">
                        <button type="submit" class="btn btn-primary btn-lg">Ver Agenda</button>
                      </div>
                      <input type="hidden" name="ispostback" value="periodo">
                    <% End If
                  End If
                End If
              End If %>
            </form>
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
