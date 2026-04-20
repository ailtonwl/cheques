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
  Response.Write("<title>" & title & " | Cadastrar Pessoas</title>")
  LoggedIn = Session("loginID")

  If LoggedIn <> "" Then

    '============IF IS A POST BACK============
    DIM n1, n2, erro, vrtotal, fNome, fEmail, fTelefone, fCelular, fSenha, fAceUsu, fFisJur
    
    erronumero = 0

    if request.form("ispostback") = 1 then
      
      ' VERIFICANDO SE JÁ ESTÁ CADASTRADO

      fCpf   =  replace(request.form("cpf"), "'", "''")

      fAceUsu = replace(request.form("aceusu"), "'", "''")
      if fAceUsu = "on" then
        fAceUsu = "S"
      else
        fAceUsu = "N"
      end if

      if erronumero = 0 then
        Set dConn = Server.CreateObject("ADODB.Connection")
        dConn.Open "PROVIDER=MICROSOFT.JET.OLEDB.4.0;DATA SOURCE=" & database_path

        Set cRS2 = Server.CreateObject("ADODB.recordset")
        StrSQL = "SELECT * FROM PESSOAS_04 WHERE CPFCNPJ_04 = '" & fCpf & "';"

        cRS2.Open StrSQL, dConn, 1, 3

        contregistro = cRS2.recordcount
        if contregistro > 0 then
          infoerro = "CPF ou CNPJ j&aacute; cadastrado!!"
          erronumero = 1
        end if
        cRS2.Close
        Set cRS2 = Nothing
        dconn.close
        set dconn = nothing
      end if
      if erronumero = 0 then
        if fAceUsu <> "S" then

        '    VERIFICAR SE SERÁ NECESSARIO **********

        end if
      end if
      if erronumero = 0 then
        if allow_html = "no" then
          message = RemoveHTMLtags(message)
        else
          message = PreSubmit2(message)
        end if

        fCpf = replace(request.form("cpf"), "'", "''")

        if len(fCpf) > 11 then
          fFisJur = "J"
        else
          fFisJur = "F"
        End If
        fTelefone = replace(request.form("Telefone"), "'", "''")
        fCelular = replace(request.form("Celukar"), "'", "''")
        fNome = replace(request.form("Nome"), "'", "''")
        fFisJur = replace(fFisJur, "'", "''")

        Set dConn = Server.CreateObject("ADODB.Connection")
        dConn.Open "PROVIDER=MICROSOFT.JET.OLEDB.4.0;DATA SOURCE=" & database_path
        Set cRS2 = Server.CreateObject("ADODB.recordset")
        StrSQL = "PESSOAS_04"
        cRS2.Open StrSQL, dConn, 1, 3
        cRS2.AddNew

        cRS2("NOME_04") = fNome
        cRS2("CPFCNPJ_04") = fCpf
        cRS2("FISJUR_04") = fFisJur
        cRS2("Telefone_04") = fTelefone
        cRS2("Celular_04") = fCelular
        cRS2("DTINC_04") = date()
        cRS2("ATIVO_04") = "S"
        cRS2("CLIENTE_04") = "S"
        cRS2("FORNECEDOR_04") = "S"
        cRS2("OUTRO_04") = "S"

        cRS2.Update
        cRS2.Close
        Set cRS2 = Nothing
        dconn.close
        set dconn = nothing
      end if  ' erronumero = 0 then

    end if ' request.form("ispostback") = 1

    '============End POSTBACK Section============
    %>

    <script>
      function Enum(num){
        if (document.all)
          var tecla = event.keyCode;
        else if(document.layers)
          var tecla = num.which;
        if (tecla > 47 && tecla < 58)
          return true;
        else
        {
          if (tecla != 8)
            event.keyCode = 0;
          else
            return true;
        }
      }
    </script>

    <%
    function ZeroData(data) 
      Dim dia, mes
      dia=day(data)
      mes= month(data)
      If dia<10 Then dia="0" & dia
      If mes<10 Then mes="0" & mes
      ZeroData = dia & "/" & mes & "/" & year(data) 
    end function
  end if ' LoggedIn <> "" Then
  %>
  
</head>

<body>

  <!-- INÍCIO DO CABEÇALHO -->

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

    <!-- FIM DO CABEÇALHO -->
  <%
  If LoggedIn <> "" Then
  %>
    <!-- aqui começa o formulário -->
    <div class="container mt-5">
      <div class="row">
          <div class="col-lg-12 col-md-12 col-sm-12 col-xs-12">
              <div class="card">
                  <div class="card-body">
                      <h5 class="card-title">Cadastro de Pessoas/Empresas</h5>
                      <p class="card-text">Complete o formul&aacute;rio abaixo para cadastrar uma nova <code>Pessoa ou Empresa</code>.</p>
                    <% if request.form("ispostback") <> 1 then
                      %>
                        <form action="cadpessoa.asp" method="post" name="form1" id="form1">
                          <div class="mb-3">
                            <label for="nome" class="form-label">Nome Completo</label>
                            <input type="text" class="form-control form-control-lg" id="nome" name="nome" maxlength="50" placeholder="Nome Completo" required />
                          </div>
                          <div class="mb-3">
                            <label for="cpf" class="form-label">CPF ou CNPJ</label>
                            <input type="tel" class="form-control form-control-lg" id="cpf" name="cpf" maxlength="14" placeholder="Somente n&uacute;meros" required />
                          </div>
                          <div class="mb-3">
                            <label for="telefone" class="form-label">Telefone</label>
                            <input type="text" class="form-control form-control-lg" id="telefone" name="telefone" maxlength="10" placeholder="Somente n&uacute;meros" />
                          </div>
                          <div class="mb-3">
                            <label for="celular" class="form-label">Celular</label>
                            <input type="text" class="form-control form-control-lg" id="celular" name="celular" maxlength="11" placeholder="Somente n&uacute;meros" />
                          </div>
                          <div class="d-grid gap-2 d-md-block">
                            <button name="Enviar" type="submit" id="enviar" class="btn btn-primary">Enviar</button>
                            <a class="btn btn-outline-secondary" href="manutencao.asp" role="button">Voltar</a>
                          </div>
                          <input type="hidden" name="ispostback" value="1">

                        </form>
                      <%
                      else
          if erronumero <> 0 then
            response.write "<div class='alert alert-warning' role='alert' style='text-align: center;'>"
              response.write infoerro
            response.write "</div>"
          else
            response.write "<div class='alert alert-success' role='alert' style='text-align: center;'>"
              response.write "Usu&aacute;rio Cadastrado Com Sucesso!!"
            response.write "</div>"
            response.write "<div class='d-grid gap-2'>"
              response.write "<a class='btn btn-primary' href='listapessoas.asp' role='button'>Voltar</a>"
            response.write "</div>"
          end if 
        end if ' ispostback <> 1
        %>
        <div style="height: 5%;">&nbsp;</div>

      </div>
      
    </div>
  <%
  else
  	response.redirect("inicio.asp")
  end if ' LoggedIn <> "" Then
  %>
  <div class="clear"></div>
  <div class="container" style="background-color: darkgreen; height:50px; margin-top: 1%; vertical-align:middle;">
    <p style="color:#FFFFFF; font-size:12px;  text-align:center; line-height:40px;">&copy;2022 Workline Inform&aacute;tica. Todos os direitos reservados.</p>
  </div>
  <script src="https://cdn.jsdelivr.net/npm/bootstrap@5.2.2/dist/js/bootstrap.bundle.min.js" integrity="sha384-OERcA2EqjJCMA+/3y+gxIOqMEjwtxJY7qPCqsdltbNJuaOe923+mo//f6V8Qbsw3" crossorigin="anonymous"></script>
</body>
</html>