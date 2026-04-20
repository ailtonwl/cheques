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
  Response.Write("<title>" & title & " | Lista Descontados</title>")
  LoggedIn = Session("loginID")
  iduscnx = Session("iducnx")
  Dim fAceUsu, iUsuFirst, iUsuLast, I, situacao, yContaDes, yStatus, legenda, total, url_siga
  Dim yProcura, ispostback, strSqlInicio, strSqlCondicao, strSqlFim, ySQL, mySQLcondicao, yDtFim, yDtInicio, fDtFim, fDtInicio
  Dim idName, idDel, qContas, tipoConf, nrRegs
  Dim xInicio, xFim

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

      ' ATUALIZA STATUS DOS CHEQUES

      ' Set dataRS = Server.CreateObject("ADODB.recordset")

      ' StrSQL = "UPDATE CHEQUES_01 SET STATUS_01 = 'L', DTPAGTO_01 = DTBOMPARA_01 WHERE DATE() > DTBOMPARA_01 and STATUS_01 = 'B' and ATIVO_01 = 'S';"
      ' dataRS.Open StrSQL, dConn, 1, 3

      ' Set dataRS = Nothing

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

      if request.form("ispostback") = "1" then

        if request.form("dtinicio") = "" then
          yDtInicio = "01-01-2000"
        else
          yDtInicio = replace(request.form("dtinicio"), "'", "''")
          yDtInicio = mid(yDtInicio, 6,2) & "-" & mid(yDtInicio, 9,2) & "-" & mid(yDtInicio,1,4)
        End If
        if request.form("dtfim") = "" then
          yDtFim = "12-31-2050"
        else
          yDtFim = replace(request.form("dtfim"), "'", "''")
          yDtFim = mid(yDtFim,6,2) & "-" & mid(yDtFim, 9,2) & "-" & mid(yDtFim, 1,4)
        End If

        fDtInicio = replace(request.form("dtinicio"), "'", "''")
        fDtInicio = mid(fDtInicio,7,4) & "-" & mid(fDtInicio, 4,2) & "-" & mid(fDtInicio, 1,2)
        fDtFim = replace(request.form("dtfim"), "'", "''")
        fDtFim = mid(fDtFim,7,4) & "-" & mid(fDtFim, 4,2) & "-" & mid(fDtFim, 1,2)

        if request.form("procura") = "" then
          yProcura = "X"
        else
          yProcura = request.form("procura")
        End If

        if request.form("contades") = "" then
          yContaDes = 0
        else
          yContaDes = request.form("contades")
        End If

        yStatus = request.form("status")

        strSqlInicio = "SELECT DISTINCT id_01, NOME_04, NUMERO_01, VALOR_01, STATUS_01, DTBOMPARA_01, NOMECONTA_05, NOMEBANCO_02, DTDESCONTO_01, DTPAGTO_01 " & _
        "FROM CHEQUES_01, BANCOS_02, PESSOAS_04, CONTA_05 WHERE "
        strSqlFim = " order by DTBOMPARA_01;"

        if (yContaDes =  0) and (yProcura =  "X") then
          strSqlCondicao = "CHEQUES_01.ativo_01 = 'S' and ID_04 = PESSOAS_04_ID_04 and BANCOS_02_ID_02 = ID_02 and CONTA_05_ID_05 = ID_05 and " & _
          "STATUS_01 = '" & yStatus & "'"
        else ' (yContaDes =  0) and (yProcura =  "X")
          if (yContaDes <> 0) and (yProcura <> "X") then
            strSqlCondicao = "CHEQUES_01.ativo_01 = 'S' and ID_04 = PESSOAS_04_ID_04 and BANCOS_02_ID_02 = ID_02 and CONTA_05_ID_05 " & _
            " = ID_05 and ID_05 = " & yContaDes & " and STATUS_01 = '" & yStatus & "' and (NOME_04 LIKE '%" & yProcura & "%' or NUMERO_01 LIKE '%" & yProcura & "%')"
          else ' (yContaDes <> 0) and (yProcura <> "X")
            if (yContaDes <> 0) and (yProcura = "X") then
              strSqlCondicao = "CHEQUES_01.ativo_01 = 'S' and ID_04 = PESSOAS_04_ID_04 and BANCOS_02_ID_02 = ID_02 and CONTA_05_ID_05 " & _
              " = ID_05 and ID_05 = " & yContaDes & " and STATUS_01 = '" & yStatus & "'"
            else ' (yContaDes <> 0) and (yProcura = "X")
              if (yContaDes = 0) and (yProcura <> "X") then
                strSqlCondicao = "CHEQUES_01.ativo_01 = 'S' and ID_04 = PESSOAS_04_ID_04 and BANCOS_02_ID_02 = ID_02 and CONTA_05_ID_05 = ID_05 and " & _
                "STATUS_01 = '" & yStatus & "' and (NOME_04 LIKE '%" & yProcura & "%' or NUMERO_01 LIKE '%" & yProcura & "%')"
              else ' (yContaDes = 0) and (yProcura <> "X")
                strSqlCondicao = "CHEQUES_01.ativo_01 = 'S' and ID_04 = PESSOAS_04_ID_04 and BANCOS_02_ID_02 = ID_02 and CONTA_05_ID_05 = ID_05"
              End If ' (yContaDes = 0) and (yProcura <> "X")
            End If ' (yContaDes <> 0) and (yProcura = "X")
          End If ' (yContaDes <> 0) and (yProcura <> "X")
        End If ' (yContaDes =  0) and (yProcura =  "X")

        strSqlCondicao = strSqlCondicao & "and DTBOMPARA_01 >= #" & yDtInicio & "# and DTBOMPARA_01 <= #" & yDtFim & "# "

      else ' request.form("ispostback") = "1"
        If (request.form("ispostback") = "2") Then

          If (Request.Form("recuperar") = "Recuperar Selecionadas") Then
            tipoConf = "recuperar"
          End If

          If tipoConf <> "recuperar" Then
            For i = 0 To Request.Form("qtdReg")
              idName = "i" & i
              idDel = "id" & i
              if replace(Request.Form(idName), "'", "''") = "on" then
                Set dataRS = Server.CreateObject("ADODB.recordset")
                StrSQL = "DELETE FROM CHEQUES_01 WHERE ID_01 = " & request.form(idDel) & ";"

                'Response.Write("<br />StrSQL: " & StrSQL)
                'Response.End

                dataRS.Open StrSQL, dConn, 1, 3
              end if
            Next
          Else
            If (tipoConf = "recuperar") Then

              For i = 0 To Request.Form("qtdReg")
                idName = "i" & i
                idDel = "id" & i
                if replace(Request.Form(idName), "'", "''") = "on" then

                  Set dataRS = Server.CreateObject("ADODB.recordset")
                  dataSQL="UPDATE CHEQUES_01 SET STATUS_01 = 'B', DTPAGTO_01 = Null WHERE id_01 = " & Request.Form(idDel) & ";"

                  dataRS.Open dataSQL, dConn, 1, 3
                  Set dataRS = Nothing
                End If
              Next
            End If
          End if
        End If    ' (request.form("ispostback") = "2")

        yContaDes = 0
        yStatus = "L"   ' B -> de bom para
        yProcura = "X"
        strSqlInicio = "SELECT DISTINCT id_01, NOME_04, NUMERO_01, VALOR_01, STATUS_01, DTBOMPARA_01, NOMECONTA_05, " & _
                    "NOMEBANCO_02, DTDESCONTO_01, DTPAGTO_01 " & _
                    "FROM CHEQUES_01, BANCOS_02, PESSOAS_04, CONTA_05 WHERE "
        strSqlCondicao = "ATIVO_01='S' and PESSOAS_04_ID_04 = ID_04 and BANCOS_02_ID_02 = ID_02 and CONTA_05_ID_05 = ID_05 " & _
                    "and STATUS_01 = '" & yStatus & "'"
        strSqlFim = " order by DTBOMPARA_01;"
      End If ' request.form("ispostback") = "1"

      StrSQL = strSqlInicio & strSqlCondicao & strSqlFim

      ySQL = StrSQL
      mySQLcondicao = Replace(strSqlCondicao, "'", "*#")

      'Response.Write("ySQL: " & ySQL)
      'Response.End

      Set dataRS = Server.CreateObject("ADODB.recordset")

      dataRS.Open StrSQL, dConn, 1, 3
      contregistro = dataRS.recordcount

      if contregistro > 0 then
        dataUsu = dataRS.GetRows()
        iUsuFirst = LBound(dataUsu, 2)
        iUsuLast  = UBound(dataUsu, 2)
      end if

      dataRS.Close
      Set dataRS = Nothing

      If (yStatus = "B") Then
        Set dataRS = Server.CreateObject("ADODB.recordset")
        dataSQL="SELECT NrConta_05, NomeConta_05, Limite_05 FROM Conta_05 where Ativo_05 = 'S' and Limite_05 > 0;"

        dataRS.Open dataSQL, dConn, 1, 3
        qContas = dataRS.recordcount - 1
        if qContas > 0 then
          Dim iFirst, iLast, J
          Dim matrix()
          ReDim matrix(3, qContas)
          data = dataRS.GetRows()
          iFirst = LBound(data, 2)
          iLast = UBound(data, 2)
          For i = iFirst To iLast
            matrix(0,I) = data(0,I)
            matrix(1,I) = data(1,I)
            matrix(2,I) = data(2,I)
            matrix(3,I) = 0
          Next
          dataRS.Close
          Set dataRS = Nothing

          ' dconn.close
          ' set dconn = nothing
        end if ' qContas > 0
      End If ' (yStatus = "B")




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
          <div class="card-header"><b>Lista de Cheques Descontados</b></div>
          <div class="card-body">
            <!-- <a class="btn btn-primary btn-sm" href="filtrarcheques.asp" role="button">Filtrar</a> -->
            <%
            if contregistro > 0 then
              legenda = ""
              if yContaDes <> 0 or yStatus <> "X" then
                if yContaDes <> 0 then
                  if yContaDes <> 0 and yStatus <> "X" then
                    legenda = "Conta: " & dataUsu(6,0) & " | "
                  else
                    legenda = "Conta: " & dataUsu(6,0)
                  End If
                End If
                if yStatus <> "X" then
                  if legenda <> "" then
                    if yStatus = "B" then
                      legenda = legenda & "Situa&ccedil;&atilde;o: Descontado"
                    else
                      legenda = legenda & "Situa&ccedil;&atilde;o: Liberado"
                    End If
                  else
                    if yStatus = "B" then
                      legenda = "Situa&ccedil;&atilde;o: Descontado"
                    else
                      legenda = "Situa&ccedil;&atilde;o: Liberado"
                    End If
                  End If
                End If
              End If
              if yProcura <> "X" then
                if legenda <> "" then
                  legenda = legenda & " | "
                End If
                legenda = legenda & "Procurar: " & yProcura
              End If
              if (Request.Form("dtinicio") <> "") or (Request.Form("dtfim") <> "") then
                xInicio = Request.Form("dtinicio")
                xInicio = mid(xInicio, 9,2) & "-" & mid(xInicio, 6,2) & "-" & mid(xInicio,1,4)
                xFim = Request.Form("dtfim")
                xFim = mid(xFim, 9,2) & "-" & mid(xFim, 6,2) & "-" & mid(xFim,1,4)
                legenda = legenda & " | Per&iacute;odo: de " & xInicio & " at&eacute;: " & xFim
              End If

              response.write "<span style='font-weight: bold;'>" & legenda & "</span>"
              response.write "<hr />"

              If (yStatus = "B") Then
                For I = iUsuFirst to iUsuLast
                  For J = 0 To qContas
                    If (matrix(1,J) = dataUsu(6,I)) Then
                      matrix(3,J) = matrix(3,J) + dataUsu(3,I)
                    End If
                  Next
                Next
                Response.Write("<table class='table table-sm table-light table-hover align-top'>")
                  %>
                  <thead style=''>
                    <th scope="col" style="background: #c4c4c4;">Nr.Conta</th>
                    <th scope="col" style="background: #c4c4c4;">Nome Conta</th>
                    <th scope="col" style='text-align: right; background: #c4c4c4;'>Limite</th>
                    <th scope="col" style='text-align: right; background: #c4c4c4;'>Utilizado</th>
                  </thead>
                  <tbody>
                    <%
                    For I = 0 To qContas
                      Response.Write("<tr>")
                        Response.Write("<td>" & matrix(0,I) & "</td>")
                        Response.Write("<td>" & matrix(1,I) & "</td>")
                        Response.Write("<td style='text-align: right;'>" & FormatNumber(matrix(2,I),2) & "</td>")
                        Response.Write("<td style='text-align: right;'>" & FormatNumber(matrix(3,I),2) & "</td>")
                      Response.Write("</tr>")
                    Next
                  Response.Write("<tbody>")
                Response.Write("</table>")
              End If
              %>



              <div class="d-grid gap-2 d-md-block" style="margin-bottom: 1em;">
                <form action="relcheques.asp" Target="_blank" method="post" name="formImp" id="formImp">
                  <% Response.Write("<input type='hidden' name='inicioSQL' value='" & strSqlInicio & "'>") %>
                  <% Response.Write("<input type='hidden' name='condicaoSQL' value='" & mySQLcondicao & "'>") %>
                  <% Response.Write("<input type='hidden' name='fimSQL' value='" & strSqlFim & "'>") %>
                  <% Response.Write("<input type='hidden' name='chequeLeg' value='" & legenda & "'>") %>
                  <input type="hidden" name="ispostback" value="0">
                  <button type="submit" class="btn btn-dark btn-sm">Imprimir</button>
                  <a class="btn btn-primary btn-sm" href="filtrarcheques.asp" role="button">Filtrar</a>
                </form>
              </div>
              <form action="listacheques.asp" method="post" name="form2" id="form2">
                <div class="d-grid gap-2 d-md-block">
                  <button name="Enviar" type="submit" id="enviar" class="btn btn-danger btn-sm">Excluir Selecionadas</button>
                  <input name="recuperar" type="submit" id="recuperar" class="btn btn-secondary btn-sm" value="Recuperar Selecionadas" />
                  <a href="inccheque.asp" class="btn btn-success btn-sm">Novo Cheque</a>
                </div>
                <div>&nbsp;</div>
                <table class="table table-sm table-light table-hover align-top">
                  <thead>
                    <tr>
                      <th scope="col" style="rowspan:2; width: 1%; background: mediumseagreen;">X</th>
                      <th scope="col" style="rowspan:2; background:mediumseagreen;">&nbsp;</th>
                      <th scope="col" style="rowspan:2; background:mediumseagreen;">&nbsp;</th>
                      <th scope="col" style="vertical-align: text-top; background: mediumseagreen;">Emitente<br /><span style="color: brown;">Conta</span></th>
                      <%
                      If (yStatus <> "B") Then
                        Response.Write("<th scope='col' style='vertical-align: text-top; background: mediumseagreen;'>Cheque-Banco<br /><span style='color: brown;'>Bom Para - Baixa</span></th>")
                      Else
                        Response.Write("<th scope='col' style='vertical-align: text-top; background: mediumseagreen;'>Cheque-Banco<br /><span style='color: brown;'>Bom Para</span></th>")
                      End If
                      %>
                      <th scope="col" style="text-align: right; vertical-align: text-top; background: mediumseagreen;">Valor<br /><span style="color: brown;">Situa&ccedil;&atilde;o</span></th>
                    </tr>
                  </thead>
                  <tbody>
                    <%
                    total = 0
                    For I = iUsuFirst to iUsuLast
                      idName = "i" & i
                      idDel = "id" & i
                      total = total + dataUsu(3,I)
                      if dataUsu(4,I) = "C" then
                        situacao = "Cadastrado"
                      else
                        if dataUsu(4,I) = "B" then
                          situacao = "Descontado"
                        else
                          if dataUsu(4,I) = "L" then
                            situacao = "Liberado"
                          else
                            if dataUsu(4,I) = "D" then
                              situacao = "Devolvido"
                            End If
                          End If
                        End If
                      End If
                      response.write("<tr>")

                        Response.Write("<td style='width: 1%'>")
                          Response.Write("<input type='checkbox' id='" & idName & "' name='" & idName & "' />")
                        Response.Write("</td>")

                        Response.Write("<td style='width: 1%'>")
                          Response.Write("<a href='editacheques.asp?acao=" & dataUsu(0,I) & "'><img src='img/editpage.png' width='16' height='16' /></a>")
                        Response.Write("</td>")

                        Response.Write("<td style='width: 1%'>")
                        If (situacao = "Descontado") Then
                          Response.Write("<a href='baixarcheques.asp?acao=" & dataUsu(0,I) & "'><img src='img/apply.png' width='16' height='16' /></a>")
                        Else
                          Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")

                        Response.Write("<td>" & dataUsu(1,I) & "<br /><span style='color: brown;'>" & dataUsu(6,I) & "</span></td>")
                        If (IsNull(dataUsu(9,I))) Then
                          Response.Write("<td>" & dataUsu(2,I) & "-" & dataUsu(7,I) & "<br /><span style='color: brown;'>" & dataUsu(5,I) & "</span></td>")
                        Else
                          Response.Write("<td>" & dataUsu(2,I) & "-" & dataUsu(7,I) & "<br /><span style='color: brown;'>" & dataUsu(5,I) & " - " & dataUsu(9,I) & "</span></td>")
                        End If
                        Response.Write("<td style='text-align: right;'>" & FormatCurrency(dataUsu(3,I),2) & "<br /><span style='color: brown;'>" & situacao & "</span></td>")
                      response.write("</tr>")
                      Response.Write("<input type='hidden' id='" & idDel & "' name='" & idDel & "' value='" & dataUsu(0, i) & "' />")
                    Next %>
                  </tbody>
                  <input type="hidden" name="ispostback" value="2">
                  <% Response.Write("<input type='hidden' name='qtdReg' value='" & iUsuLast & "'>") %>
                </table>
              </form>
              <div class="text-end" style="background: mediumseagreen;">
                <p style="background:mediumseagreen; line-height: 50px; padding-right: 5px;"><span style="color: black; font-weight: bold;">TOTAL: <% Response.Write(FormatCurrency(total)) %></span></p>
              </div>
            <% else %>
              <div class="text-center mt-5 mb-5 jumbotron">
                <h5>Nenhum <code>Cheque</code> registrado ainda.</h5>
              </div>
            <% end if %>
            <hr/>
            <div class="container text-end">
              <div class="row justify-content-end">
                <div class="col-4" style="text-align: left;">
                  <form action="relcheques.asp" Target="_blank" method="post" name="form1" id="form1">
                    <% Response.Write("<input type='hidden' name='inicioSQL' value='" & strSqlInicio & "'>") %>
                    <% Response.Write("<input type='hidden' name='condicaoSQL' value='" & mySQLcondicao & "'>") %>
                    <% Response.Write("<input type='hidden' name='fimSQL' value='" & strSqlFim & "'>") %>
                    <% Response.Write("<input type='hidden' name='chequeLeg' value='" & legenda & "'>") %>
                    <input type="hidden" name="ispostback" value="0">
                    <button type="submit" class="btn btn-dark btn-sm">Imprimir</button>
                  </form>
                </div>
                <div class="col-8">
                  <a class="btn btn-outline-secondary btn-sm" href="inicio.asp" role="button">Voltar</a>
                </div>
              </div>
            </div>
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
