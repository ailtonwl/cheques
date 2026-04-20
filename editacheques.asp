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
  Response.Write("<title>" & title & " | Editar Descontado</title>")
  LoggedIn = Session("loginID")
  iduscnx = Session("iducnx")
  Dim fAceUsu, xAcao, dataPessoa, iPesFirst, iPesLast, vNomePessoa, vNomeBanco, vNomeConta, vDataBom, dataAtual
  Dim idPessoa, idBanco, idConta, nrCheque, vrCheque, nrAgencia, nrConta, dataBom, dataDesconto, fAtivo, I, vDtBaixa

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

      xAcao = Request.QueryString("acao")
      if xAcao = "" then
        xAcao = 0
      End If

      'Response.Write("<br />Acao: " & Request.QueryString("acao"))
      'Response.Write("<br />estorno: " & Request.QueryString("estorno"))
      'Response.End

      If (Request.QueryString("estorno") = "S") Then
        ' ESTORNA BAIXA DO CHEQUE DESCONTADO

        Set dataRS = Server.CreateObject("ADODB.recordset")

        StrSQL = "UPDATE CHEQUES_01 SET STATUS_01 = 'B', DTPAGTO_01 = NULL WHERE ID_01 = " & Request.QueryString("acao") & ";"
        dataRS.Open StrSQL, dConn, 1, 3

        Set dataRS = Nothing
        response.redirect("listacheques.asp")
      Else
        if Request.Form("ispostback") = "" then

          ' CARREGANDO AS CONTAS CADASTRADOS
          Set dConn = Server.CreateObject("ADODB.Connection")
          dConn.Open "PROVIDER=MICROSOFT.JET.OLEDB.4.0;DATA SOURCE=" & database_path
          
          Set dataRS = Server.CreateObject("ADODB.recordset")
          StrSQL = "SELECT ID_05, NOMECONTA_05 FROM CONTA_05 WHERE ATIVO_05 = 'S';"

          dataRS.Open StrSQL, dConn, 1, 3

          contregistro = dataRS.recordcount
          if contregistro > 0 then
          dataConta = dataRS.GetRows()
            iConFirst = LBound(dataConta, 2)
            iConLast  = UBound(dataConta, 2)
          End If

          dataRS.Close
          Set dataRS = Nothing

          ' CARREGANDO OS BANCOS CADASTRADOS
          Set dConn = Server.CreateObject("ADODB.Connection")
          dConn.Open "PROVIDER=MICROSOFT.JET.OLEDB.4.0;DATA SOURCE=" & database_path
          
          Set dataRS = Server.CreateObject("ADODB.recordset")
          StrSQL = "SELECT ID_02, CODBANCO_02, NOMEBANCO_02 FROM BANCOS_02 WHERE ATIVO_02 = 'S';"
    
          dataRS.Open StrSQL, dConn, 1, 3
    
          contregistro = dataRS.recordcount
          if contregistro > 0 then
            dataBanco = dataRS.GetRows()
            iBanFirst = LBound(dataBanco, 2)
            iBanLast  = UBound(dataBanco, 2)
          End If
    
          dataRS.Close
          Set dataRS = Nothing

          ' CARREGANDO O NOME DA PESSOA EMITENTE DO CHEQUE CADASTRADO
          Set dataRS = Server.CreateObject("ADODB.recordset")
          dataSQL="SELECT NOME_04 FROM CHEQUES_01, PESSOAS_04 where " & _
          " id_01 = " & Request.QueryString("acao") & " and PESSOAS_04_ID_04 = ID_04;"

          dataRS.Open dataSQL, dConn, 1, 3

          vNomePessoa = dataRS("NOME_04")
          dataRS.Close
          Set dataRS = Nothing

          ' CARREGANDO O NOME DO BANCO REFERENTE AO CHEQUE CADASTRADO
          Set dataRS = Server.CreateObject("ADODB.recordset")
          dataSQL="SELECT NOMEBANCO_02 FROM CHEQUES_01, BANCOS_02 where " & _
          " id_01 = " & Request.QueryString("acao") & " and BANCOS_02_ID_02 = ID_02;"

          dataRS.Open dataSQL, dConn, 1, 3

          vNomeBanco = dataRS("NOMEBANCO_02")
          dataRS.Close
          Set dataRS = Nothing

          ' CARREGANDO O NOME DA CONTA REFERENTE AO CHEQUE CADASTRADO
          Set dataRS = Server.CreateObject("ADODB.recordset")
          dataSQL="SELECT NOMECONTA_05 FROM CHEQUES_01, CONTA_05 where " & _
          " id_01 = " & Request.QueryString("acao") & " and CONTA_05_ID_05 = ID_05;"

          dataRS.Open dataSQL, dConn, 1, 3

          vNomeConta = dataRS("NOMECONTA_05")
          dataRS.Close
          Set dataRS = Nothing

          ' CARREGANDO AS PESSOAS CADASTRADAS
          Set dConn = Server.CreateObject("ADODB.Connection")
          dConn.Open "PROVIDER=MICROSOFT.JET.OLEDB.4.0;DATA SOURCE=" & database_path
          
          Set dataRS = Server.CreateObject("ADODB.recordset")
          StrSQL = "SELECT ID_04, NOME_04 FROM PESSOAS_04 WHERE ATIVO_04 = 'S';"
    
          dataRS.Open StrSQL, dConn, 1, 3
    
          contregistro = dataRS.recordcount
          if contregistro > 0 then
            dataPessoa = dataRS.GetRows()
            iPesFirst = LBound(dataPessoa, 2)
            iPesLast  = UBound(dataPessoa, 2)
          End If
    
          dataRS.Close
          Set dataRS = Nothing

          xAcao = Request.QueryString("acao")
          if xAcao = "" then
            xAcao = 0
          End If
        
          Set dataRS = Server.CreateObject("ADODB.recordset")
          dataSQL="SELECT * FROM CHEQUES_01 where id_01 = " & xAcao & ";"
      
          dataRS.Open dataSQL, dConn, 1, 3
          contregistro = dataRS.recordcount
          if contregistro > 0 then
            data = dataRS.GetRows()
          End If
          dataRS.Close
          Set dataRS = Nothing

          idPessoa = data(1,0)
          idBanco = data(2,0)
          idConta = data(3,0)
          nrCheque = replace(data(5,0), "'", "''")
          vrCheque = replace(data(6,0), "'", "''")
          nrAgencia = replace(data(7,0), "'", "''")
          nrconta = replace(data(8,0), "'", "''")
          dataBom = replace(data(9,0), "'", "''")
          dataBom = mid(dataBom,7,4) & "-" & mid(dataBom, 4,2) & "-" & mid(dataBom, 1,2)
          dataDesconto = replace(data(10,0), "'", "''")
          dataDesconto = mid(dataDesconto,7,4) & "-" & mid(dataDesconto, 4,2) & "-" & mid(dataDesconto, 1,2)
          If (IsNull(data(15,0))) Then
            vDtBaixa = ""
          Else
            vDtBaixa = replace(data(15,0), "'", "''")
            vDtBaixa = mid(vDtBaixa,7,4) & "-" & mid(vDtBaixa, 4,2) & "-" & mid(vDtBaixa, 1,2)
          End If

          fAtivo = replace(data(14,0), "'", "''")

        else

          fAtivo = replace(request.form("ativo"), "'", "''")
          if fAtivo = "on" then
            fAtivo = "S"
          else
            fAtivo = "N"
          end if

          dataAtual = date()
          vDataBom = CDate(Request.Form("dtbom"))
        
          Set dataRS = Server.CreateObject("ADODB.recordset")
          dataSQL="SELECT * FROM CHEQUES_01 where id_01 = " & Request.Form("id") & ";"

          dataRS.Open dataSQL, dConn, 1, 3

          'if (vDataBom < dataAtual) and (dataRS("STATUS_01") <> "B") then
          '  dataRS("STATUS_01") = "L" 
          'else          
          '  dataRS("STATUS_01") = "B" 
          'End If
          dataRS("PESSOAS_04_ID_04") = Request.Form("pessoa")
          dataRS("BANCOS_02_ID_02") = Request.Form("banco")
          dataRS("CONTA_05_ID_05") = Request.Form("contades")
          dataRS("NUMERO_01") = Request.Form("nrcheque")
          dataRS("VALOR_01") = corrigeValor(Request.Form("valor"))
          dataRS("AGENCIA_01") = Request.Form("agencia")
          dataRS("DTBOMPARA_01") = Request.Form("dtbom")
          dataRS("DTDESCONTO_01") = Request.Form("dtdesc")
          dataRS("DTALT_01") = date()
          dataRS("ATIVO_01") = fAtivo
    
          dataRS.Update
          dataRS.Close
          Set dataRS = Nothing
          dconn.close
          set dconn = nothing
          response.redirect("listacheques.asp")
                
        End If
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
            <div class="card-header"><b>Alterar Dados do Cheque Descontado</b></div>
            <div class="card-body">
              <% if request.form("ispostback") = "" then %>
                
                <form class="row g-3" action="editacheques.asp" method="post" name="form1" id="form1">
                  <!-- <div class="text-center">
                    <div class="col-12" style="background-color: #a9f694; padding-left: 1%; padding-right: 1%; text-align: center;">
                      Dados sobre o cheque
                    </div>
                  </div> -->
                  <div class="col-auto">
                    <label for="pessoa" class="form-label">Emitente do Cheque</label>
                    <select name="pessoa" id="pessoa" class="form-select form-select-lg mb-3" aria-label="">
                      <% 
                      Response.Write("<option value='" & idPessoa & "' selected>" & vNomePessoa & "</option>")
                      
                      For I = iPesFirst to iPesLast 
                        response.Write("<option value='" & dataPessoa(0,I) & "'>" & dataPessoa(1,I) & "</option>")
                      Next 
                      %>
                    </select>
                  </div>
                  <div class="col-auto">
                    <label for="banco" class="form-label">Banco</label>
                    <select name="banco" id="banco" class="form-select form-select-lg mb-3" aria-label="">
                      <% 
                      Response.Write("<option value='" & idBanco & "' selected>" & vNomeBanco & "</option>")
                      For I = iBanFirst to iBanLast 
                        response.Write("<option value='" & dataBanco(0,I) & "'>" & dataBanco(1,I) & " - " & dataBanco(2,I) & "</option>")
                      Next 
                      %>
                    </select>
                  </div>
                  <div class="col-auto">
                    <label for="agencia" class="form-label">N&oast; da Agencia</label>
                    <% Response.Write("<input value='" & nrAgencia & "' type='text' class='form-control form-control-lg' id='agencia' name='agencia' maxlength='4' placeholder='1234' required />") %>
                  </div>

                  <div class="col-auto">
                    <label for="conta" class="form-label">Conta</label>
                    <% Response.Write("<input value='" & nrConta & "' type='text' class='form-control form-control-lg' id='conta' name='conta' maxlength='11' required />") %>
                  </div>

                  <div class="col-auto">
                    <label for="nrcheque" class="form-label">N&uacute;mero do Cheque</label>
                    <% Response.Write("<input value='" & nrCheque & "' type='text' class='form-control form-control-lg' id='nrcheque' name='nrcheque' maxlength='15' required />") %>
                  </div>

                  <div class="col-auto">
                    <label for="valor" class="form-label">Valor do Cheque</label>
                    <% Response.Write("<input value='" & FormatNumber(vrCheque,2) & "' type='text' class='form-control form-control-lg' id='valor' name='valor' maxlength='20' onkeypress='return valorOnly(event);' required />") %>
                  </div>
                  <div class="w-100"></div>
                  <div class="text-center">
                    <div class="col-12" style="background-color: #a9f694; padding-left: 1%; padding-right: 1%; text-align: center;">
                      Dados sobre o desconto
                    </div>
                  </div>
                  <div class="col-auto">
                    <label for="dtdesc" class="form-label">Data do Desconto</label>
                    <% Response.Write("<input type='date' class='form-control form-control-lg' id='dtdesc' name='dtdesc' placeholder='dd-mm-yyyy' value='" & dataDesconto & "' />") %>
                  </div>
                  <div class="col-auto">
                    <label for="dtbom" class="form-label">Bom Para</label>
                    <% Response.Write("<input value='" & dataBom & "' type='date' class='form-control form-control-lg' id='dtbom' name='dtbom' placeholder='dd-mm-yyyy' required />") %>
                  </div>
                  <div class="col-auto">
                    <label for="contades" class="form-label">conta</label>
                    <select name="contades" id="contades" class="form-select form-select-lg mb-3" aria-label="">
                      <% 
                      Response.Write("<option value='" & idConta & "' selected>" & vNomeConta & "</option>")
                      For I = iConFirst to iConLast 
                        response.Write("<option value='" & dataConta(0,I) & "'>" & dataConta(1,I) & "</option>")
                      Next 
                      %>
                    </select>
                  </div>
                  <% 
                  If (vDtBaixa <> "") Then
                    Response.Write("<div class='col-auto'>")
                      Response.Write("<label for='dtbaixa' class='form-label'>Data da Baixa</label>")
                      Response.Write("<input type='date' class='form-control form-control-lg' id='dtbaixa' name='dtbaixa' placeholder='dd-mm-yyyy' value='" & vDtBaixa & "' readonly />")
                    Response.Write("</div>")
                  End If
                  Response.Write("<div class='input-group mb-3'>")
                    if fAtivo = "S" then
                      Response.Write("<input class='form-check-input' type='checkbox' id='ativo' name='ativo' checked>")
                    else
                      Response.Write("<input class='form-check-input' type='checkbox' id='ativo' name='ativo'>")
                    End If
                    Response.Write("<label class='form-check-label' for='ativo'>&nbsp;&nbsp;Cheque Ativo</label>")
                  Response.Write("</div>")
                  Response.Write("<input type='hidden' name='ispostback' value='1'>")
                  Response.write("<input type='hidden' name='id' value='" & xAcao & "'>") 
                  %>

                  <div class="d-grid gap-2 d-md-block">
                    <button name="Enviar" type="submit" id="enviar" class="btn btn-primary">Alterar</button>
                    <%
                    'Response.Write("<br />estorno no Formulario: " & Request.QueryString("estorno"))
                    If (vDtBaixa <> "") Then
                      Response.write("<a class='btn btn-outline-danger' href='editacheques.asp?estorno=S&acao=" & xAcao & "' role='button'>Estornar Baixa</a>")
                    End If
                    %>
                    <a class="btn btn-outline-secondary" href="listacheques.asp" role="button">Voltar</a>
                  </div>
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