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
  Response.Write("<title>" & title & " | Lista Pr&eacute;-datado</title>")
  LoggedIn = Session("loginID")
  iduscnx = Session("iducnx")
  Dim fAceUsu, iUsuFirst, iUsuLast, I, situacao, yContaDes, yStatus, legenda, vrTotal, url_siga, linhaPar, corFundo, ySQL
  Dim yProcura, ispostback, strSqlInicio, strSqlFim, strSqlCondicao, yDtInicio, yDtFim, fDtInicio, fDtFim, xInicio, xFim
  Dim idName, idDel
  Dim mySQLcondicao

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

      ' ATUALIZA STATUS DOS CHEQUES
      ' DAR BAIXA SOMENTE MANUAL - NÃO DAR BAIXA AUTOMATICAMENTE - SOLICITADO EM 30/03/2023

      'Set dataRS = Server.CreateObject("ADODB.recordset")

      'StrSQL = "UPDATE CHPREDATA_07 SET STATUS_07 = 'P' WHERE DATE() > DTPREDATA_07;"
      'dataRS.Open StrSQL, dConn, 1, 3

      'Set dataRS = Nothing
    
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

        strSqlInicio = "SELECT DISTINCT id_07, DESTINAT_07, NRCHEQUE_07, VALOR_07, STATUS_07, DTEMISSAO_07, DTPREDATA_07, NOMECONTA_05, DESCR_07, DTPAGTO_07 " & _
                        "FROM CHPREDATA_07, PESSOAS_04, CONTA_05 WHERE "
        strSqlFim = " order by DTPREDATA_07;"  

        if (yContaDes =  0) and (yProcura =  "X") then
          strSqlCondicao = "ativo_07 = 'S' and CONTA_05_ID_05 = ID_05 and " & _ 
                            "STATUS_07 = '" & yStatus & "' "
        else
          if (yContaDes <> 0) and (yProcura <> "X") then
            strSqlCondicao = "ativo_07 = 'S' and CONTA_05_ID_05 = ID_05 " & _
                            "and ID_05 = " & yContaDes & " and STATUS_07 = '" & yStatus & "' " & _
                            "and (DESTINAT_07 LIKE '%" & yProcura & "%' or NRCHEQUE_07 LIKE '%" & yProcura & "%' " & _
                            "or DESCR_07 LIKE '%" & yProcura & "%') "
          else
            if (yContaDes <> 0) and (yProcura = "X") then
              strSqlCondicao = "ativo_07 = 'S' and CONTA_05_ID_05 = ID_05 " & _
                              "and ID_05 = " & yContaDes & " and STATUS_07 = '" & yStatus & "' "
            else
              if (yContaDes = 0) and (yProcura <> "X") then
                strSqlCondicao = "ativo_07 = 'S' and CONTA_05_ID_05 = ID_05 and " & _ 
                                "STATUS_07 = '" & yStatus & "' and (DESTINAT_07 LIKE '%" & yProcura & "%' " & _ 
                                "or DESCR_07 LIKE '%" & yProcura & "%' or NRCHEQUE_07 LIKE '%" & yProcura & "%') "
              else
                strSqlCondicao = "ativo_07 = 'S' and CONTA_05_ID_05 = ID_05 "
              End If
            End If
          End If
        End If

        strSqlCondicao = strSqlCondicao & "and DTPREDATA_07 >= #" & yDtInicio & "# and DTPREDATA_07 <= #" & yDtFim & "# "

      else
        If (request.form("ispostback") = "2") Then
          For i = 0 To Request.Form("qtdReg")
            idName = "i" & i
            idDel = "id" & i
            if replace(Request.Form(idName), "'", "''") = "on" then
              Set dataRS = Server.CreateObject("ADODB.recordset")
              StrSQL = "DELETE FROM CHPREDATA_07 WHERE ID_07 = " & request.form(idDel) & ";"

              'Response.Write("<br />StrSQL: " & StrSQL)
              'Response.End

              dataRS.Open StrSQL, dConn, 1, 3
            end if
          Next
        End If    ' VER SE ISSO RESOLVE
        yContaDes = 0
        yStatus = "A"
        yProcura = "X"
        strSqlInicio = "SELECT DISTINCT id_07, DESTINAT_07, NRCHEQUE_07, VALOR_07, STATUS_07, DTEMISSAO_07, DTPREDATA_07, NOMECONTA_05, DESCR_07, DTPAGTO_07 " & _
                        "FROM CHPREDATA_07, PESSOAS_04, CONTA_05 WHERE "
        strSqlCondicao = "ATIVO_07='S' and CONTA_05_ID_05 = ID_05 and STATUS_07 = '" & yStatus & "'"

        
        
        strSqlFim = " order by DTPREDATA_07;"
      End If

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
          <div class="card-header"><b>Lista de Cheques Pr&eacute;-Datados</b></div>
          <div class="card-body">
            <!-- <a class="btn btn-primary btn-sm" href="filtrarchequespre.asp" role="button">Filtrar</a> -->
            <% if contregistro > 0 then %>
              <%
              legenda = ""
              if yContaDes <> 0 or yStatus <> "X" then
                if yContaDes <> 0 then
                  if yContaDes <> 0 and yStatus <> "X" then
                    legenda = "Conta: " & dataUsu(7,0) & " | "
                  else
                    legenda = "Conta: " & dataUsu(7,0)
                  End If
                End If
                if yStatus <> "X" then
                  if legenda <> "" then
                    if yStatus = "P" then
                      legenda = legenda & "Situa&ccedil;&atilde;o: Pago"
                    else
                      legenda = legenda & "Situa&ccedil;&atilde;o: Aberto"
                    End If
                  else
                    if yStatus = "P" then
                      legenda = "Situa&ccedil;&atilde;o: Pago"
                    else
                      legenda = "Situa&ccedil;&atilde;o: Aberto"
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
              %>
              <!-- <table class="table table-sm table-light table-striped table-hover align-top" style="font-size: 0.7em;"> -->

                <div class="d-grid gap-2 d-md-block" style="margin-bottom: 1em;">
                  <form action="relchequespre.asp" Target="_blank" method="post" name="form1" id="form1">
                    <% Response.Write("<input type='hidden' name='inicioSQL' value='" & strSqlInicio & "'>") %>
                    <% Response.Write("<input type='hidden' name='condicaoSQL' value='" & mySQLcondicao & "'>") %>
                    <% Response.Write("<input type='hidden' name='fimSQL' value='" & strSqlFim & "'>") %>
                    <% Response.Write("<input type='hidden' name='chequeLeg' value='" & legenda & "'>") %>
                    <input type="hidden" name="ispostback" value="0">
                    <button type="submit" class="btn btn-dark btn-sm">Imprimir</button>
                    <a class="btn btn-primary btn-sm" href="filtrarchequespre.asp" role="button">Filtrar</a>
                  </form>
                </div>

              <form action="listachequespre.asp" method="post" name="form2" id="form2">
                <div class="d-grid gap-2 d-md-block">
                  <button name="Enviar" type="submit" id="enviar" class="btn btn-danger btn-sm">Excluir Selecionadas</button>
                  <a href="incchequepre.asp" class="btn btn-success btn-sm">Novo Pr&eacute;-datado</a>
                </div>
                <div>&nbsp;</div>
                <table class="table table-sm table-light table-hover align-top">
                  <thead>
                    <tr>
                      <th scope="col" style="rowspan:2; width: 1%; background: mediumseagreen;">X</th>
                      <th scope="col" style="rowspan:2; background:mediumseagreen;">&nbsp;</th>
                      <th scope="col" style="rowspan:2; background:mediumseagreen;">&nbsp;</th>
                      <th scope="col" style="vertical-align: text-top; background:mediumseagreen;">
                        <span style="color: brown;">Conta - &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Cheque</span>
                        <%
                        'if yStatus = "P" then
                        ' Response.Write("<br />Favorecido -   Descri&ccedil;&atilde;o - Pagamento")
                        'Else
                          Response.Write("<br />Favorecido -   Descri&ccedil;&atilde;o")
                        'End If
                        %>
                      </th>
                      <th scope="col" style="vertical-align: text-top; background:mediumseagreen;"><span style="color: brown;">Emiss&atilde;o - &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Bom Para</span></th>
                      <th scope="col" style="vertical-align: text-top; background:mediumseagreen; text-align: right;"><span style="color: brown;">Valor</span>
                        <%
                        if yStatus = "P" then
                          Response.Write("<br />Pagamento")
                        Else
                          Response.Write("&nbsp;")
                        End If
                        %>
                      </th>
                    </tr>
                    <tr>
                      <%
                      'if yStatus = "P" then
                      '  Response.Write("<th colspan='6' scope='col' style='vertical-align: text-top; background:mediumseagreen;'>Favorecido -   Descri&ccedil;&atilde;o - Pagamento</th>")
                      'Else
                      '  Response.Write("<th colspan='6' scope='col' style='vertical-align: text-top; background:mediumseagreen;'>Favorecido -   Descri&ccedil;&atilde;o</th>")
                      'End If
                      %>
                    </tr>
                  </thead>
                  <tbody>
                    <% 
                    
                    vrTotal = 0
                    linhaPar = False
                    For I = iUsuFirst to iUsuLast
                      idName = "i" & i
                      idDel = "id" & i
                      'linhaPar = not linhaPar
                      'if linhaPar then
                      '  corFundo = "#FFFFFF"
                      'else
                      '  corFundo = "#CCCCCC"
                      'End If

                      vrTotal = vrTotal + dataUsu(3,I)
                      if dataUsu(4,I) = "A" then
                        situacao = "Aberto"      ' id_07, DESTINAT_07, NRCHEQUE_07, VALOR_07, STATUS_07, DTEMISSAO_07, DTPREDATA_07, NOMECONTA_05, DESCR_07, DTPAGTO_07
                      else
                        situacao = "Pago"
                      End If
                      response.write("<tr>")
                        Response.Write("<td style='width: 1%'>")
                          Response.Write("<input type='checkbox' id='" & idName & "' name='" & idName & "' />")
                        Response.Write("</td>")
                        'response.write("<a href='editarpessoa.asp?acao=" & dataUsu(0,I) & "' class='btn btn-outline-primary btn-sm'><img src='img/editpage.png' /></a>")
                        Response.Write("<td style='width: 1%'>")
                          Response.Write("<a href='editachequespre.asp?acao=" & dataUsu(0,I) & "'><img src='img/editpage.png' width='16' height='16' /></a>")
                        Response.Write("</td>")
                        If (situacao = "Aberto") Then
                          Response.Write("<td style='width: 1%'>")
                            Response.Write("<a href='baixarchequepre.asp?acao=" & dataUsu(0,I) & "'><img src='img/apply.png' width='16' height='16' /></a>")
                          Response.Write("</td>")
                        Else
                          Response.Write("<td style='width: 1%'>")
                            Response.Write("&nbsp;")
                          Response.Write("</td>")
                        End If
                        Response.Write("<td><span style='color: brown;'>" & dataUsu(7,I) & " - " & dataUsu(2,I) & "</span>")
                        'Response.Write("<td colspan='3'>&nbsp;</td>")
                        
                        'if yStatus = "P" then
                        '  Response.Write("<br />" & dataUsu(1,I) & " - " & dataUsu(8,I) & " | Pago em " & dataUsu(9,I))
                        'Else
                          Response.Write("<br />" & dataUsu(1,I) & " - " & dataUsu(8,I))
                        'End If
                        Response.Write("</td>")
                        Response.Write("<td style='color: brown;'>" & dataUsu(5,I) & " - " & dataUsu(6,I) & "</td>")
                        Response.Write("<td style='color: brown; text-align: right;'>" & FormatCurrency(dataUsu(3,I),2))
                        if yStatus = "P" then
                          Response.Write("<br /><span style='color: black;'>" & dataUsu(9,I) & "</span>")
                        Else
                          Response.Write("<br />&nbsp;")
                        End If
                      Response.Write("</td></tr>")
                      'response.write("<tr>")
                      '  Response.Write("<td colspan='3'>&nbsp;</td>")
                        
                      '  if yStatus = "P" then
                      '    Response.Write("<td colspan='3'>" & dataUsu(1,I) & " - " & dataUsu(8,I) & " | Pago em " & dataUsu(9,I) & "</td>")
                      '  Else
                      '    Response.Write("<td colspan='3'>" & dataUsu(1,I) & " - " & dataUsu(8,I) & "</td>")
                      '  End If
                      'Response.Write("</tr>")
                      Response.Write("<input type='hidden' id='" & idDel & "' name='" & idDel & "' value='" & dataUsu(0, i) & "' />")
                    Next
                    %>
                  </tbody>
                  <input type="hidden" name="ispostback" value="2">
                  <% Response.Write("<input type='hidden' name='qtdReg' value='" & iUsuLast & "'>") %>
                </form>
              </table>
              <div class="text-end">
                <p style="background:mediumseagreen; line-height: 50px; padding-right: 5px;"><span style="color: black; font-weight: bold;">TOTAL: <% Response.Write(FormatCurrency(vrTotal)) %></span></p>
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
                  <form action="relchequespre.asp" Target="_blank" method="post" name="form1" id="form1">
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
