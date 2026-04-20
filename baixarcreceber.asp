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
  Response.Write("<title>" & title & " | Baixar Conta a Receber</title>")
  LoggedIn = Session("loginID")
  iduscnx = Session("iducnx")
  Dim fAceUsu, vAcao, dataAtual, vDataBom, dNumConta, dNomeConta
  Dim fNomeConta, fNomePessoa, fDescricao, fNrCheque, fVrCheque, fDataBom, fDtPagto, fDataEmissao, fAtivo, I, vDtPagto, fContaDes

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

      erronumero = 0

      if Request.Form("ispostback") = "" then

        vAcao = Request.QueryString("acao")
        if vAcao = "" then
          vAcao = 0
        End If

        Set dataRS = Server.CreateObject("ADODB.recordset")
        dataSQL="SELECT RECEBER_09.*, NOMECONTA_05, NOME_04, ID_05 FROM RECEBER_09, CONTA_05, PESSOAS_04 where PESSOAS_04_ID_04 = ID_04 " & _
                " AND CONTA_05_ID_05 = ID_05 and ID_09 = " & vAcao & ";"

        'Response.Write("<br />dataSQL: " & dataSQL)
        'Response.End

        dataRS.Open dataSQL, dConn, 1, 3

        If (dataRS("VRPAGO_09") = 0) Then
          fContaDes = dataRS("ID_05")
          fNomeConta = dataRS("NOMECONTA_05")
          fNomePessoa = dataRS("NOME_04")
          fDescricao = dataRS("DESCRICAO_09")
          fNrCheque = replace(dataRS("NRDOC_09"), "'", "''")
          fVrCheque = replace(dataRS("VALOR_09"), "'", "''")
          fDataBom = replace(dataRS("VENCIMENTO_09"), "'", "''")
          fDataBom = mid(fDataBom, 1,2) & "-" & mid(fDataBom, 4,2) & "-" & mid(fDataBom,7,4)
          vDtPagto = Date
          vDtPagto = mid(vDtPagto,7,4) & "-" & mid(vDtPagto, 4,2) & "-" & mid(vDtPagto, 1,2)
          fDataEmissao = replace(dataRS("EMISSAO_09"), "'", "''")
          fDataEmissao = mid(fDataEmissao, 1,2) & "-" & mid(fDataEmissao, 4,2) & "-" & mid(fDataEmissao,7,4)
          fAtivo = replace(dataRS("ATIVO_09"), "'", "''")

          dataRS.Close
          Set dataRS = Nothing

          ' CARREGANDO AS CONTAS CADASTRADOS
          
          Set dataRS = Server.CreateObject("ADODB.recordset")
          StrSQL = "SELECT ID_05, NRCONTA_05, NOMECONTA_05 FROM CONTA_05 WHERE ATIVO_05 = 'S';"

          dataRS.Open StrSQL, dConn, 1, 3

          contregistro = dataRS.recordcount
          if contregistro > 0 then
            dataConta = dataRS.GetRows()
            iConFirst = LBound(dataConta, 2)
            iConLast  = UBound(dataConta, 2)
            'If (qErro > 0) Then
              For i = iConFirst To iConLast Step 1
                If (dataConta(0,i) = Int(fContaDes)) Then
                  dNomeConta = dataConta(2,I)
                  dNumConta = dataConta(1,I)
                End If
              Next
            'End If
          End If

          dataRS.Close
          Set dataRS = Nothing

          if contregistro < 1 then
            response.write "Nao e possivel cadastrar cheque sem nenhuma conta cadastrada."
            response.end
          End If

        Else
          erronumero = 1
          infoerro = "Conta a Receber J&aacute; Quitada!"
        End If
      else

        dataAtual = date()
        vDataBom = CDate(Request.Form("dtbaixa"))
      
        Set dataRS = Server.CreateObject("ADODB.recordset")
        dataSQL="SELECT * FROM RECEBER_09 where id_09 = " & Request.Form("fId") & ";"

        dataRS.Open dataSQL, dConn, 1, 3

        if (vDataBom <= dataAtual) then
          dataRS("STATUS_09") = "P" 
        else          
          dataRS("STATUS_09") = "A" 
        End If

        dataRS("PAGTO_09") = Request.Form("dtbaixa")
        dataRS("VRPAGO_09") = corrigeValor(Request.Form("fVrPago"))
  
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
            <div class="card-header"><b>Quitar Conta a Receber</b></div>
            <div class="card-body">
              <%
              if request.form("ispostback") = "" then
                if erronumero = 0 then
                  %>

                  <form class="row g-3" action="baixarcreceber.asp" method="post" name="form1" id="form1">
                    <div class="col-auto">
                      <label for="pessoa" class="form-label">Fornecedor</label>
                      <% Response.Write("<input class='form-control form-control-lg' type='text' value='" & fNomePessoa & "' id='pessoa' name='pessoa' disabled readonly>") %>                  
                    </div>
                    <div class="col">
                      <label for="descricao" class="form-label">Descri&ccedil;&atilde;o</label>
                      <% Response.Write("<input class='form-control form-control-lg' type='text' value='" & fDescricao & "' id='descricao' name='descricao' disabled readonly>") %>
                    </div>
                    <div class="w-100"></div>
                    <div class="col-auto">
                      <label for="nrcheque" class="form-label">N&uacute;mero do Documento</label>
                      <% Response.Write("<input class='form-control form-control-lg' type='text' value='" & fNrCheque & "' id='nrcheque' name='nrcheque' disabled readonly>") %>                  
                    </div>

                    <div class="col-auto">
                      <label for="valor" class="form-label">Valor</label>
                      <% Response.Write("<input class='form-control form-control-lg' type='text' value='" & "R$ " & FormatNumber(fVrCheque,2) & "' id='valor' name='valor' disabled readonly>") %>       
                    </div>
                    <div class="col-auto">
                      <label for="dtemissao" class="form-label">Data da Emiss&atilde;o</label>
                      <% Response.Write("<input class='form-control form-control-lg' type='text' value='" & fDataEmissao & "' id='dtemissao' name='dtemissao' disabled readonly>") %>
                    </div>
                    <div class="col-auto">
                      <label for="dtbom" class="form-label">Vencimento</label>
                      <% Response.Write("<input class='form-control form-control-lg' type='text' value='" & fDataBom & "' id='dtbom' name='dtbom' disabled readonly>") %>
                    </div>
                    <div class="col-auto">
                      <div style="height: 50%;"></div>
                      <div>
                      <% if fAtivo = "S" then
                        Response.Write("<input class='form-check-input' type='checkbox' id='ativo' name='ativo' checked disabled readonly>")
                      else
                        Response.Write("<input class='form-check-input' type='checkbox' id='ativo' name='ativo' disabled readonly>")
                      End If %>
                      <label class="form-check-label" for="ativo">&nbsp;&nbsp;Conta a Receber Ativa</label>
                      </div>
                    </div>
                    <hr />
                    <div class="col-auto">
                      <label for="dtbaixa" class="form-label">Data do Recebimento</label>
                      <% Response.Write("<input value='" & vDtPagto & "' type='date' class='form-control form-control-lg' id='dtbaixa' name='dtbaixa' placeholder='dd-mm-aaaa' required />") %>
                    </div>
                    <div class="col-auto">
                      <label for="fVrPago" class="form-label">Valor Recebimento</label>
                      <% Response.Write("<input class='form-control form-control-lg' type='text' value='" & FormatNumber(fVrCheque,2) & "' id='fVrPago' name='fVrPago' onkeypress='return valorOnly(event);' required />") %>       
                    </div>
                    <div class="mb-3">
                      <label for="contades" class="form-label">Conta Para Creditar</label>
                      <select name="contades" id="contades" class="form-select form-select-lg mb-3" aria-label="">
                        <% 
                        Response.Write("<option value='" & fContaDes & "' selected>'" & dNumConta & " - " & dNomeConta & "'</option>")
                        For I = iConFirst to iConLast 
                          response.Write("<option value='" & dataConta(0,I) & "'>" & dataConta(1,I) & " - " & dataConta(2,I) & "</option>")
                        Next 
                        %>
                      </select>
                    </div>
                    <div class="d-grid gap-2 d-md-block">
                      <button name="Enviar" type="submit" id="enviar" class="btn btn-primary">Quitar</button>
                      <a class="btn btn-outline-secondary" href="listacontareceber.asp" role="button">Voltar</a>
                    </div>

                    <input type="hidden" name="ispostback" value="1">
                    <% Response.write("<input type='hidden' name='fId' value='" & vAcao & "'>") %>
                  </form>
                  <%
                Else ' então erronumero <> 0
                  response.write "<div class='alert alert-warning' role='alert' style='text-align: center;'>"
                    response.write infoerro
                  response.write "</div>" %>
                  <div class="text-left">
                    <a class="btn btn-outline-secondary mb-3" href="listacontareceber.asp" role="button">Voltar</a>
                  </div>
                  <%
                End If
              Else
                response.redirect("listacontareceber.asp")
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