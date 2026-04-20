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
  Response.Write("<title>" & title & " | Excluir Ag&ecirc;ncia Banc&aacute;ria</title>")
  LoggedIn = Session("loginID")
  iduscnx = Session("iducnx")
  Dim fAceUsu, nomeUsu, idUsu, nrConta, idAgencia, codAgencia, nomeAgencia

  ' PEGAR O NOME DA PESSOA LOGADA

  If LoggedIn <> "" Then
    erronumero = 0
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
      nomeUsu = data(1,0)
      fAceUsu = data(2,0)
      
      '	Data is retrieved so close all connections
      dataRS.Close
      Set dataRS = Nothing

    end if
    if fAceUsu = "S" then

      if request.form("ispostback") = 1 then

        if request.form("idUsu") > 0 then

          Set dataRS = Server.CreateObject("ADODB.recordset")
          StrSQL = "SELECT id_05 FROM CONTA_05 WHERE AGENCIAS_03_ID_03 = " & request.form("idUsu") & ";"

          dataRS.Open StrSQL, dConn, 1, 3

          contregistro = dataRS.recordcount

          if contregistro > 0 then
            infoerro = "Exclua antes as contas banc&aacute;rias vinculadas a esta ag&ecirc;ncia!!"
            erronumero = 1
          end if
          dataRS.Close
          Set dataRS = Nothing

          if erronumero = 0 then  
          
            Set dataRS = Server.CreateObject("ADODB.recordset")
            StrSQL = "DELETE FROM AGENCIAS_03 WHERE ID_03 = " & request.form("idUsu") & ";"
      
            dataRS.Open StrSQL, dConn, 1, 3
            ' response.redirect("listaagencias.asp")

          End If
        End If
      End If
      If request.form("ispostback") = "" then
        Set dataRS = Server.CreateObject("ADODB.recordset")
        dataSQL="SELECT ID_03, NOMEAGENCIA_03, CODAGENCIA_03 FROM AGENCIAS_03 where id_03 = " & Request.QueryString("acao") & ";"

        dataRS.Open dataSQL, dConn, 1, 3

        idAgencia = dataRS("ID_03")
        nomeAgencia = dataRS("NOMEAGENCIA_03")
        codAgencia = dataRS("CODAGENCIA_03")
        dataRS.Close
        Set dataRS = Nothing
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
          <div class="card-header">
            <b>
              <% response.write "Confirma a exclus&atilde;o da Agencia: " & nomeAgencia & " - " & codAgencia %>
            </b>
          </div>
          <div class="card-body">
            <%
            If request.form("ispostback") = "" then

              if contregistro > 0 then %>
                <p class="card-text">Depois de confirmada a exclus&atilde;o, n&atilde;o h&aacute; como recuperar o cadastro novamente.</p>
                <form class="row g-3" action="excluiragencia.asp" method="post" name="form1" id="form1">
                  <% Response.Write("<input type='hidden' name='idUsu' value='" & idAgencia & "'>") %>
                  <input type="hidden" name="ispostback" value="1">
                  <div class="text-left">
                    <button type="submit" class="btn btn-primary mb-3">Excluir</button>
                    <a class="btn btn-outline-secondary mb-3" href="listaagencias.asp" role="button">Cancelar</a>
                  </div>
                </form>

              <% else %>
                <div class="text-center mt-5 mb-5 jumbotron">
                  <h5>Nenhuma <code>Ag&ecirc;ncia</code> registrada ainda.</h5>
                </div>
              <% end if
            else
              if erronumero <> 0 then
                response.write "<div class='alert alert-warning' role='alert' style='text-align: center;'>"
                  response.write infoerro
                response.write "</div>"
                response.write "<div class='d-grid gap-2'>"
                response.write "<a class='btn btn-primary' href='listaagencias.asp' role='button'>Voltar</a>"
                response.write "</div>"
  
              else
                response.write "<div class='alert alert-success' role='alert' style='text-align: center;'>"
                response.write "Ag&ecirc;ncia Banc&aacute;ria Exclu&iacute;da Com Sucesso!!"
                response.write "</div>"
                response.write "<div class='d-grid gap-2'>"
                response.write "<a class='btn btn-primary' href='listaagencias.asp' role='button'>Voltar</a>"
                response.write "</div>"
              end if 
            end if 
            %>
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
