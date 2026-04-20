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
  Response.Write("<title>" & title & " | Editar Conta Banc&aacute;ria</title>")
  LoggedIn = Session("loginID")
  iduscnx = Session("iducnx")
  Dim fAceUsu, xAcao, vNomeConta, vIdAgencia, vNrConta, vrLimite, vNomeAgencia
  Dim idConta, idAgencia, nrConta, fAtivo, I, dataAtual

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

        ' CARREGANDO AS AGENCIAS CADASTRADOS
        Set dConn = Server.CreateObject("ADODB.Connection")
        dConn.Open "PROVIDER=MICROSOFT.JET.OLEDB.4.0;DATA SOURCE=" & database_path
        
        Set dataRS = Server.CreateObject("ADODB.recordset")
        StrSQL = "SELECT ID_03, CODAGENCIA_03, NOMEAGENCIA_03 FROM AGENCIAS_03 WHERE ATIVO_03 = 'S';"

        dataRS.Open StrSQL, dConn, 1, 3

        contregistro = dataRS.recordcount
        if contregistro > 0 then
          dataBanco = dataRS.GetRows()
          iBanFirst = LBound(dataBanco, 2)
          iBanLast  = UBound(dataBanco, 2)
        End If

        dataRS.Close
        Set dataRS = Nothing

        ' CARREGANDO O NOME DA AGENCIA REFERENTE A CONTA CADASTRADA
        Set dataRS = Server.CreateObject("ADODB.recordset")
        dataSQL="SELECT NOMEAGENCIA_03 FROM AGENCIAS_03, CONTA_05 where " & _
        " id_05 = " & Request.QueryString("acao") & " and AGENCIAS_03_ID_03 = ID_03;"

        dataRS.Open dataSQL, dConn, 1, 3

        vNomeAgencia = dataRS("NOMEAGENCIA_03")
        dataRS.Close
        Set dataRS = Nothing


        xAcao = Request.QueryString("acao")
        if xAcao = "" then
          xAcao = 0
        End If
      
        Set dataRS = Server.CreateObject("ADODB.recordset")
        dataSQL="SELECT * FROM CONTA_05 where id_05 = " & xAcao & ";"
    
        dataRS.Open dataSQL, dConn, 1, 3
        contregistro = dataRS.recordcount
        if contregistro > 0 then
          data = dataRS.GetRows()
        End If
        dataRS.Close
        Set dataRS = Nothing

        vIdAgencia = data(1,0)
        vnomeConta = data(2,0)
        vNrConta = replace(data(3,0), "'", "''")
        vrLimite = replace(data(4,0), "'", "''")
        fAtivo = replace(data(7,0), "'", "''")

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
        dataSQL="SELECT * FROM CONTA_05 where id_05 = " & Request.Form("id") & ";"

        dataRS.Open dataSQL, dConn, 1, 3

        dataRS("AGENCIAS_03_ID_03") = Request.Form("idAgencia")
        dataRS("NOMECONTA_05") = Request.Form("nome")
        dataRS("NRCONTA_05") = Request.Form("nrconta")
        dataRS("LIMITE_05") = corrigeValor(Request.Form("limite"))
        dataRS("DTALT_05") = date()
        dataRS("ATIVO_05") = fAtivo
  
        dataRS.Update
        dataRS.Close
        Set dataRS = Nothing
        dconn.close
        set dconn = nothing
        response.redirect("listacontas.asp")
              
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
            <div class="card-header"><b>Alterar Dados da Conta Banc&aacute;ria Registrada</b></div>
            <div class="card-body">
              <% if request.form("ispostback") = "" then %>
                
                <form action="editarconta.asp" method="post" name="form1" id="form1">
                  <div class="mb-3">
                    <label for="idagencia" class="form-label">Ag&ecirc;ncia Banc&aacute;ria</label>
                    <select name="idagencia" id="idagencia" class="form-select form-select-lg mb-3" aria-label="">
                      <% 
                      Response.Write("<option value='" & vIdAgencia & "' selected>" & vNomeAgencia & "</option>")
                      
                      For I = iBanFirst to iBanLast 
                        response.Write("<option value='" & dataBanco(0,I) & "'>" & dataBanco(1,I) & " - " & dataBanco(2,I) & "</option>")
                      Next 
                      %>
                    </select>
                  </div>
                  <div class="mb-3">
                    <label for="nome" class="form-label">Nome Conta</label>
                    <% Response.Write("<input value='" & vNomeConta & "' type='text' class='form-control form-control-lg' id='nome' name='nome' maxlength='80' placeholder='Nome da Conta' required />") %>
                  </div>
                  <div class="mb-3">
                    <label for="nrconta" class="form-label">N&uacute;mero da Conta</label>
                    <% Response.Write("<input value='" & vNrConta & "' type='text' class='form-control form-control-lg' id='nrconta' name='nrconta' maxlength='15' required />") %>
                  </div>
                  <div class="mb-3">
                    <label for="limite" class="form-label">Limite de Desconto</label>
                    <% Response.Write("<input value='" & FormatNumber(vrLimite,2) & "' type='text' class='form-control form-control-lg' id='limite' name='limite' maxlength='20' onkeypress='return valorOnly(event);' required />") %>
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
                    <a class="btn btn-outline-secondary" href="listacontas.asp" role="button">Voltar</a>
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
  <script>
    function valorOnly(evt) {
    evt = (evt) ? evt : event;
    var charCode = (evt.charCode) ? evt.charCode : ((evt.keyCode) ? evt.keyCode : ((evt.which) ? evt.which : 0));
    var retorno = true;
    if (charCode < 44 || charCode > 57) {
        retorno = false;
    }
    if (charCode == 45 && charCode == 47) {
        retorno = false;
    }
    return retorno;
    }
  </script>
</body>
</html>