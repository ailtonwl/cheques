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
  Response.Write("<title>" & title & " | Listar Usu&aacute;rios</title>")
  LoggedIn = Session("loginID")
  iduscnx = Session("iducnx")
  Dim fAceUsu, iUsuFirst, iUsuLast, I, tele, celu, telefones, rstUsuarios, strSQLUsuarios, adCmdTable, cmdChange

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

      Set dataRS = Server.CreateObject("ADODB.recordset")
      StrSQL = "SELECT id_06, Nome_06, Telefone_06, Celular_06 FROM usuarios_06 order by Nome_06;"

      dataRS.Open StrSQL, dConn, 1, 3
      contregistro = dataRS.recordcount

      if contregistro > 0 then
        dataUsu = dataRS.GetRows()
        iUsuFirst = LBound(dataUsu, 2)
        iUsuLast  = UBound(dataUsu, 2)
      end if

      dataRS.Close
      Set dataRS = Nothing


      if request.form("ispostback") = 1 then
        
        Set dataRS = Server.CreateObject("ADODB.recordset")
        StrSQL = "UPDATE Usuarios_06 SET Celular_06 = '99999999999' WHERE id_06 = 4;"
  
        dataRS.Open StrSQL, dConn, 1, 3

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
          <div class="card-header"><b>Lista de Usu&aacute;rios Registrados</b></div>
          <div class="card-body">
            <% if contregistro > 0 then %>
              <p class="card-text">Aqui est&aacute; a lista de <code>Usu&aacute;rios</code> registradas.</p>
              <table class="table table-light table-striped table-hover align-middle">
                <thead>
                  <tr>
                      <th scope="col">Nome</th>
                      <th scope="col">Tel/Celular</th>
                      <th scope="col" class="text-center">A&ccedil;&otilde;es</th>
                  </tr>
                </thead>
                <tbody>
                  <% For I = iUsuFirst to iUsuLast
                    tele = replace(dataUsu(2,I), "'", "''")
                    celu = replace(dataUsu(3,I), "'", "''")
                    if tele <> "" then
                      tele = "(" & left(tele,2) & ")" & mid(tele,3,4) & "-" & mid(tele,7,4)
                    End If
                    if celu <> "" then
                      celu = "(" & left(celu,2) & ")" & mid(celu,3,5) & "-" & mid(celu,8,4)
                    End If
                    telefones = tele & " " & celu
                     %>
                    <tr>
                      <% Response.Write("<td>" & dataUsu(1,I) & "</td>") %>
                      <% Response.Write("<td>" & telefones & "</td>") %>
                      <td class="text-center">
                        <% response.write("<a href='editausuarios.asp?acao=" & dataUsu(0,I) & "' class='btn btn-outline-primary btn-sm'><img src='img/editpage.png' /></a>") %>
                        <% response.write("<a href='excluirusuario.asp?acao=" & dataUsu(0,I) & "' class='btn btn-outline-danger btn-sm'><img src='img/delete.png' /></a>") %>
                      </td>
                    </tr>
                  <% Next %>
                </tbody>
              </table>
            <% else %>
              <div class="text-center mt-5 mb-5 jumbotron">
                <h5>Nenhum <code>Usu&aacute;rio</code> registrado ainda.</h5>
              </div>
            <% end if %>
            <hr/>
            <div class="text-end">
              <a href="cadusuario.asp" class="btn btn-primary btn-sm">Cadastrar Usu&aacute;rio</a>
              <a class="btn btn-outline-secondary btn-sm" href="manutencao.asp" role="button">Voltar</a>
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