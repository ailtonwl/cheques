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
  Response.Write("<title>" & title & " | Editar Conta a Receber</title>")
  LoggedIn = Session("loginID")
  iduscnx = Session("iducnx")
  Dim fAceUsu, xAcao, nomePessoa, vNomeConta, dataAtual, vContaDes, vNumDoc, vDataEmissao, vValor, vDtPago, vVrPago, fVrPago
  Dim idConta, fNrDoc, vrParcela, vVencimento, Emissao, vAtivo, I, vDescricao, statusConta, vIdPessoa, vNrConta, fAtivo
  Dim iPesFirst, iPesLast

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
    end if
      
    '	Data is retrieved so close all connections
    dataRS.Close
    Set dataRS = Nothing

    ' dconn.close
    ' set dconn = nothing

    if fAceUsu = "S" then

      if Request.Form("ispostback") = "" then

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

        ' CARREGANDO O NOME DA CONTA REFERENTE AO CHEQUE CADASTRADO
        Set dataRS = Server.CreateObject("ADODB.recordset")
        dataSQL="SELECT NOMECONTA_05, NRCONTA_05 FROM RECEBER_09, CONTA_05 where " & _
        " id_09 = " & Request.QueryString("acao") & " and CONTA_05_ID_05 = ID_05;"

        dataRS.Open dataSQL, dConn, 1, 3

        vNomeConta = dataRS("NOMECONTA_05")
        vNrConta = dataRS("NRCONTA_05")
        dataRS.Close
        Set dataRS = Nothing

        ' CARREGANDO AS PESSOAS CADASTRADAS
        
        Set dataRS = Server.CreateObject("ADODB.recordset")
        StrSQL = "SELECT ID_04, NOME_04 FROM PESSOAS_04 WHERE ATIVO_04 = 'S';"

        dataRS.Open StrSQL, dConn, 1, 3

        contregistro = dataRS.recordcount
        if contregistro > 0 then
          dataPes = dataRS.GetRows()
          iPesFirst = LBound(dataPes, 2)
          iPesLast  = UBound(dataPes, 2)
        End If

        dataRS.Close
        Set dataRS = Nothing

        ' CARREGANDO O NOME DA PESSOA REFERENTE A CONTA A RECEBERE CADASTRADA
        Set dataRS = Server.CreateObject("ADODB.recordset")
        dataSQL="SELECT ID_04, NOME_04 FROM PESSOAS_04, RECEBER_09 where " & _
        " id_09 = " & Request.QueryString("acao") & " and PESSOAS_04_ID_04 = ID_04;"

        'Response.Write("<br />dataSQL: " & dataSQL)
        'Response.End

        dataRS.Open dataSQL, dConn, 1, 3

        vIdPessoa = dataRS("ID_04")
        nomePessoa = dataRS("NOME_04")
        dataRS.Close
        Set dataRS = Nothing

        xAcao = Request.QueryString("acao")
        if xAcao = "" then
          xAcao = 0
        End If
      
        Set dataRS = Server.CreateObject("ADODB.recordset")
        dataSQL="SELECT * FROM RECEBER_09 where id_09 = " & xAcao & ";"
    
        dataRS.Open dataSQL, dConn, 1, 3

        vContaDes = dataRS("CONTA_05_ID_05")
        vDescricao = dataRS("DESCRICAO_09")
        vNumDoc = dataRS("NRDOC_09")
        vDataEmissao = replace(dataRS("EMISSAO_09"), "'", "''")
        vDataEmissao = mid(vDataEmissao,7,4) & "-" & mid(vDataEmissao, 4,2) & "-" & mid(vDataEmissao, 1,2)
        vVencimento = replace(dataRS("VENCIMENTO_09"), "'", "''")
        vVencimento = mid(vVencimento,7,4) & "-" & mid(vVencimento, 4,2) & "-" & mid(vVencimento, 1,2)
        vValor = replace(dataRS("VALOR_09"), "'", "''")
        If (IsNull(dataRS("PAGTO_09"))) Then
          vDtPago = ""
        Else
          vDtPago = Replace(dataRS("PAGTO_09"), "'", "''")
          vDtPago = mid(vDtPago,7,4) & "-" & mid(vDtPago, 4,2) & "-" & mid(vDtPago, 1,2)
        End If
        
        vVrPago = replace(dataRS("VRPAGO_09"), "'", "''")
        statusConta = dataRS("STATUS_09")
        vAtivo = replace(dataRS("ATIVO_09"), "'", "''")

        dataRS.Close
        Set dataRS = Nothing

      else

        'Response.Write("Nome Pessoa: " & request.form("pessoa"))
        'response.end

        fVrPago = Request.Form("fVrPago")
        vrParcela = corrigeValor(Request.Form("fValor"))
        if fVrPago = "" then
          fVrPago = 0
        End If
        If (fVrPago) > 0 Then
          statusConta = "P"
        Else
          statusConta = "A"
        End If

        fAtivo = replace(request.form("fAtivo"), "'", "''")
        if fAtivo = "on" then
          fAtivo = "S"
        else
          fAtivo = "N"
        end if

        dataAtual = date()

        Set dataRS = Server.CreateObject("ADODB.recordset")
        dataSQL="SELECT * FROM RECEBER_09 where id_09 = " & Request.Form("ipContaReceber") & ";"


        'Response.Write("<br />dataSQL: " & dataSQL)
        'Response.Write("<br />fDescricao: " & Request.Form("fDescricao"))
        'Response.Write("<br />fValor: " & Request.Form("fValor"))
        'Response.End

        dataRS.Open dataSQL, dConn, 1, 3

        dataRS("CONTA_05_ID_05") = Request.Form("fContaDes")
        dataRS("PESSOAS_04_ID_04") = Request.Form("fIdPessoa")
        dataRS("DESCRICAO_09") = Request.Form("fDescricao")
        dataRS("NRDOC_09") = Request.Form("fNrDoc")
        dataRS("EMISSAO_09") = Request.Form("fDtDesc")
        dataRS("VENCIMENTO_09") = Request.Form("fVencim")
        dataRS("VALOR_09") = vrParcela
        If (Request.form("fDtPago") <> "") Then
          dataRS("PAGTO_09") = Request.Form("fDtPago")
          If (fVrPago = 0) Then
            dataRS("PAGTO_09") = Null
          End If
        End If
        dataRS("VRPAGO_09") = Request.Form("fVrpago")
        dataRS("STATUS_09") = statusConta
        dataRS("DTALT_09") = dataAtual
        dataRS("ATIVO_09") = fAtivo
  
        dataRS.Update
        dataRS.Close
        Set dataRS = Nothing
        dconn.close
        set dconn = nothing
        response.redirect("listacontareceber.asp")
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
          <a href="inicio.asp" class="btn btn-outline-light btn-sm" style="line-height: 40px;">In&iacute;cio</a>
        </div>
      </div>
    </div>
  </div>
  <div class="container mt-5">
    <% if request.form("ispostback") = "" then %>
      <div class="row">
        <div class="col-lg-12 col-md-12 col-sm-12 col-xs-12">
          <div class="card border-dark">
            <div class="card-header"><b>Alterar Dados da Conta a Receber</b></div>
            <div class="card-body">
              <% if request.form("ispostback") = "" then %>
                
                <form class="row g-3" action="editacreceber.asp" method="post" name="form1" id="form1">
                  <% 'Response.Write("<br />idpessoa: " & idPessoa) %>
                  <div class="mb-3">
                    <label for="fIdPessoa" class="form-label">Selecione o Fornecedor</label>
                    <select name="fIdPessoa" id="fIdPessoa" class="form-select form-select-lg mb-3" aria-label="">
                      <% Response.Write("<option value='" & vIdPessoa & "'>" & nomePessoa & "<option>") %>
                      <% 
                      For I = iPesFirst to iPesLast 
                        response.Write("<option value='" & dataPes(0,I) & "'>" & dataPes(1,I) & "</option>")
                      Next 
                      %>
                    </select>
                  </div>
                  <div class="mb-3">
                    <label for="fNrDoc" class="form-label">N&uacute;mero do Documento</label>
                    <% Response.Write("<input type='text' class='form-control form-control-lg' id='fNrDoc' name='fNrDoc' maxlength='15' value='" & vNumDoc & "' required />") %>
                  </div>
                  <div class="mb-3">
                    <label for="fDtDesc" class="form-label">Data de Emiss&atilde;o</label>
                    <% Response.Write("<input type='date' class='form-control form-control-lg' id='fDtDesc' name='fDtDesc' placeholder='dd-mm-yyyy' value='" & vDataEmissao & "' min='1997-01-01' max='2050-12-31' required />") %>
                  </div>
                  <div class="mb-3">
                    <label for="fDescricao" class="form-label">Descri&ccedil;&atilde;o</label>
                    <% Response.Write("<input type='text' class='form-control form-control-lg' id='fDescricao' name='fDescricao' maxlength='50' value='" & vDescricao & "' />") %>
                  </div>
                  <div class="mb-3">
                    <label for="fValor" class="form-label">Valor</label>
                    <% Response.Write("<input type='text' class='form-control form-control-lg' id='fValor' name='fValor' maxlength='20' value='" & FormatNumber(vValor,2) & "' onkeypress='return valorOnly(event);' />") %>
                  </div>
                  <div class="mb-3">
                    <label for="fVencim" class="form-label">Vencimento</label>
                    <% Response.Write("<input type='date' class='form-control form-control-lg' id='fVencim' name='fVencim' placeholder='dd-mm-yyyy' value='" & vVencimento & "' min='1997-01-01' max='2050-12-31' required />") %>
                  </div>
                  <div class="mb-3">
                    <label for="fVrPago" class="form-label">Valor Pago</label>
                    <% Response.Write("<input type='text' class='form-control form-control-lg' id='fVrPago' name='fVrPago' maxlength='20' value='" & FormatNumber(vVrPago,2) & "' onkeypress='return valorOnly(event);' />") %>
                  </div>
                  <div class="mb-3">
                    <label for="fDtPago" class="form-label">Data do Recebimento</label>
                    <% Response.Write("<input type='date' class='form-control form-control-lg' id='fDtPago' name='fDtPago' placeholder='dd-mm-yyyy' value='" & vDtPago & "' min='1997-01-01' max='2050-12-31' />") %>
                  </div>

                  <div class="mb-3">
                    <label for="fContades" class="form-label">conta</label>
                    <select name="fContades" id="fContades" class="form-select form-select-lg mb-3" aria-label="">
                      <% 
                      Response.Write("<option value='" & vContaDes & "' selected>'" & vNrConta & " - " & vNomeConta & "'</option>")
                      For I = iConFirst to iConLast 
                        response.Write("<option value='" & dataConta(0,I) & "'>" & dataConta(1,I) & " - " & dataConta(2,I) & "</option>")
                      Next 
                      %>
                    </select>
                  </div>
                  <div class="input-group mb-3">
                    <% if vAtivo = "S" then
                      Response.Write("<input class='form-check-input' type='checkbox' id='fAtivo' name='fAtivo' checked>")
                    else
                      Response.Write("<input class='form-check-input' type='checkbox' id='fAtivo' name='fAtivo'>")
                    End If %>
                    <label class="form-check-label" for="fAtivo">&nbsp;&nbsp;Conta a Receber Ativa</label>
                  </div>
                  <div class="d-grid gap-2 d-md-block">
                    <button name="Enviar" type="submit" id="enviar" class="btn btn-primary">Enviar</button>
                    <a class="btn btn-outline-secondary" href="listacontareceber.asp" role="button">Voltar</a>
                  </div>
                  <input type="hidden" name="ispostback" value="1">
                  <% 'response.write("<input type='hidden' name='idp' value='" & idp & "'>") %>
                  <% response.write("<input type='hidden' name='ipContaReceber' value='" & xAcao & "'>") %>
                </form>

              <% else
                response.redirect("listausuarios.asp")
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