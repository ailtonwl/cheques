<% option explicit %>

<!DOCTYPE html>

<html>
<head>
  <!-- #INCLUDE FILE="setexclusivo.asp" -->
  <% Response.Write("<title>" & title & " | Lista Contas a Pagar</title>") %>
  <meta charset="iso-8859-1" />
  <meta http-equiv="X-UA-Compatible" content="IE=edge">
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <meta name="description" content="" />
  <meta name="keywords" content="" />
  <meta name="author" content="por Ailton" />
  <link rel="icon" href="img/icon.png" type="image/x-icon" />
  <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.2.2/dist/css/bootstrap.min.css" rel="stylesheet" integrity="sha384-Zenh87qX5JnK2Jl0vWa8Ck2rdkQ2Bzep5IDxbcnCeuOxjzrPF/et3URy9Bv1WTRi" crossorigin="anonymous" />
  <link rel="stylesheet" href="css/estilo.css" />

  <%
  LoggedIn = Session("loginID")
  iduscnx = Session("iducnx")
  Dim fAceUsu, iUsuFirst, iUsuLast, I, situacao, yContaDes, yStatus, legenda, vrTotal, url_siga, linhaPar, corFundo, ySQL
  Dim yProcura, ispostback, strSqlInicio, strSqlFim, strSqlCondicao, yDtInicio, yDtFim, fDtInicio, fDtFim, xInicio, xFim
  Dim idName, idDel, tipoConf, nrRegs, tituloAcao, peguntaAcao, qtdAcao, newIdDel, vDtPagto, dataAtual, vDataBom
  Dim vrParcela, indiceParc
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

      ' ATUALIZA STATUS DAS CONTAS A PAGAR
      ' não baixar automaticamente - solicitado em 30/03/2023

      'Set dataRS = Server.CreateObject("ADODB.recordset")

      'StrSQL = "UPDATE PAGAR_08 SET STATUS_08 = 'P', PAGTO_08 = VENCIMENTO_08, VRPAGO_08 = VALOR_08 " & _ 
      '          "WHERE DATE() > VENCIMENTO_08 AND VRPAGO_08 = 0;"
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

        strSqlInicio = "SELECT DISTINCT ID_08, NOME_04, NRDOC_08, VALOR_08, STATUS_08, EMISSAO_08, VENCIMENTO_08, NOMECONTA_05, DESCRICAO_08, PAGTO_08, VRPAGO_08 " & _
                        "FROM PAGAR_08, PESSOAS_04, CONTA_05 WHERE "
        strSqlFim = " order by VENCIMENTO_08;"  

        if (yContaDes =  0) and (yProcura =  "X") then
          strSqlCondicao = "ativo_08 = 'S' and PESSOAS_04_ID_04 = ID_04 and CONTA_05_ID_05 = ID_05 and " & _ 
                            "STATUS_08 = '" & yStatus & "' "
        else
          if (yContaDes <> 0) and (yProcura <> "X") then
            strSqlCondicao = "ativo_08 = 'S' and PESSOAS_04_ID_04 = ID_04 and CONTA_05_ID_05 = ID_05 " & _
                            "and ID_05 = " & yContaDes & " and STATUS_08 = '" & yStatus & "' " & _
                            "and (NOME_04 LIKE '%" & yProcura & "%' or NRDOC_08 LIKE '%" & yProcura & "%' " & _
                            "or DESCRICAO_08 LIKE '%" & yProcura & "%') "
          else
            if (yContaDes <> 0) and (yProcura = "X") then
              strSqlCondicao = "ativo_08 = 'S' and PESSOAS_04_ID_04 = ID_04 and CONTA_05_ID_05 = ID_05 " & _
                              "and ID_05 = " & yContaDes & " and STATUS_08 = '" & yStatus & "' "
            else
              if (yContaDes = 0) and (yProcura <> "X") then
                strSqlCondicao = "ativo_08 = 'S' and PESSOAS_04_ID_04 = ID_04 and CONTA_05_ID_05 = ID_05 and " & _ 
                                "STATUS_08 = '" & yStatus & "' and (NOME_04 LIKE '%" & yProcura & "%' " & _ 
                                "or DESCRICAO_08 LIKE '%" & yProcura & "%' or NRDOC_08 LIKE '%" & yProcura & "%') "
              else
                strSqlCondicao = "ativo_08 = 'S' and CONTA_05_ID_05 = ID_05 "
              End If
            End If
          End If
        End If

        strSqlCondicao = strSqlCondicao & "and VENCIMENTO_08 >= #" & yDtInicio & "# and VENCIMENTO_08 <= #" & yDtFim & "# "

      else
        If (request.form("ispostback") = "2") Then

          nrRegs = Request.Form("qtdReg")
          If (Request.Form("excluir") = "Excluir Selecionadas") Then
            tipoConf = "excluir"
          End If
          If (Request.Form("quitar") = "Quitar Selecionadas") Then
            tipoConf = "quitar"
          End If
        Else
          If (request.form("ispostback") = "3") Then

            nrRegs = Request.Form("qtdReg")
            tipoConf = Request.Form("tc")
            If (tipoConf = "excluir") Then
              For i = 0 To nrRegs - 1
                newIdDel = "id" & i

                Set dataRS = Server.CreateObject("ADODB.recordset")
                StrSQL = "DELETE FROM PAGAR_08 WHERE ID_08 = " & request.form(newIdDel) & ";"

                dataRS.Open StrSQL, dConn, 1, 3
              Next
            Else
              If (tipoConf = "quitar") Then
                dataAtual = date()
                vDataBom = CDate(Request.Form("dtbaixa"))
                indiceParc = corrigeValor(Request.Form("fVrPago")) / corrigeValor(Request.Form("vrTot"))
                
                For i = 0 To nrRegs - 1
                  newIdDel = "id" & i

                  Set dataRS = Server.CreateObject("ADODB.recordset")
                  dataSQL="SELECT * FROM PAGAR_08 where id_08 = " & Request.Form(newIdDel) & ";"

                  dataRS.Open dataSQL, dConn, 1, 3

                  vrParcela = dataRS("VALOR_08") * indiceParc

                  dataRS("STATUS_08") = "P" 

                  dataRS("PAGTO_08") = Request.Form("dtbaixa")
                  dataRS("VRPAGO_08") = vrParcela
            
                  dataRS.Update
                  dataRS.Close
                  Set dataRS = Nothing
                Next
              End If
            End If
          End If
        End If

        yContaDes = 0
        yStatus = "A"
        yProcura = "X"
        strSqlInicio = "SELECT DISTINCT ID_08, NOME_04, NRDOC_08, VALOR_08, STATUS_08, EMISSAO_08, VENCIMENTO_08, NOMECONTA_05, DESCRICAO_08, PAGTO_08, VRPAGO_08 " & _
                        "FROM PAGAR_08, PESSOAS_04, CONTA_05 WHERE "
        strSqlCondicao = "ATIVO_08='S' and PESSOAS_04_ID_04 = ID_04 and CONTA_05_ID_05 = ID_05 and STATUS_08 = '" & yStatus & "'"

        
        
        strSqlFim = " order by VENCIMENTO_08;"
      End If

      StrSQL = strSqlInicio & strSqlCondicao & strSqlFim

      ySQL = StrSQL
      mySQLcondicao = Replace(strSqlCondicao, "'", "*#")

      ' Response.Write("ySQL: " & ySQL)
      ' Response.End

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
      <%
      If (request.form("ispostback") = "2") Then
        If (tipoConf = "excluir") Then
          tituloAcao = "Confirma&ccedil;&atilde;o de Exclus&atilde;o"
        Else
          If (tipoConf = "quitar") Then
            tituloAcao = "Confirma&ccedil;&atilde;o de Quita&ccedil;&atilde;o"
          End If
        End If
        %>
        <div class="col-lg-12 col-md-12 col-sm-12 col-xs-12">
          <div class="card border-dark"> 
            <div class="card-header"><b><% Response.Write(tituloAcao) %></b></div>

            <div class="card-body">
              <form action="listacontapagar.asp" Target="_self" method="post" name="form1" id="form1">
                <table class="table table-sm table-light table-hover align-top">
                  <thead>
                    <tr>
                      <th scope="col" style="vertical-align: text-top; background: mediumseagreen;">Documento</th>
                      <th scope="col" style="vertical-align: text-top; background: mediumseagreen;">Emiss&atilde;o</th>
                      <th scope="col" style="vertical-align: text-top; background: mediumseagreen;">Vencimento</th>
                      <th scope="col" style="vertical-align: text-top; background: mediumseagreen; text-align: right;">Valor</th>
                    </tr>
                  </thead>
                  <tbody>
                    <% 
                    Set dConn = Server.CreateObject("ADODB.Connection")
                    dConn.Open "PROVIDER=MICROSOFT.JET.OLEDB.4.0;DATA SOURCE=" & database_path

                    vrTotal = 0
                    qtdAcao = 0
                    For I = 0 to nrRegs
                      idName = "i" & i
                      idDel = "id" & i


                      ' ID_08, NOME_04, NRDOC_08, VALOR_08, STATUS_08, EMISSAO_08, VENCIMENTO_08, NOMECONTA_05, DESCRICAO_08, PAGTO_08

                      response.write("<tr>")

                      if replace(Request.Form(idName), "'", "''") = "on" then
                        Set dataRS = Server.CreateObject("ADODB.recordset")
                        StrSQL = "SELECT ID_08, NRDOC_08, EMISSAO_08, VENCIMENTO_08, VALOR_08 FROM PAGAR_08 WHERE ID_08 = " & request.form(idDel) & ";"

                        'Response.Write("<br />StrSQL: " & StrSQL)
                        'Response.End

                        dataRS.Open StrSQL, dConn, 1, 3

                        newIdDel = "id" & qtdAcao

                        Response.Write("<input type='hidden' id='" & newIdDel & "' name='" & newIdDel & "' value='" & dataRS("ID_08") & "'/>")

                        Response.Write("<td>" & dataRS("NRDOC_08") & "</td>")
                        Response.Write("<td>" & dataRS("EMISSAO_08") & "</td>")
                        Response.Write("<td>" & dataRS("VENCIMENTO_08") & "</td>")
                        Response.Write("<td style='text-align: right;'>" & FormatNumber(dataRS("VALOR_08"),2) & "</td>")

                        qtdAcao = qtdAcao + 1
                        vrTotal = vrTotal + dataRS("VALOR_08")
                        dataRS.Close
                        Set dataRS = Nothing
                      End If
                    Next
                    dconn.close
                    set dconn = nothing
                    %>
                  </tbody>
                  <% 
                  Response.Write("<input type='hidden' name='qtdReg' value='" & qtdAcao & "'>") 
                  %>
                </table>
                <%
                If (tipoConf = "excluir") Then
                  peguntaAcao = "Confirma a Exclus&atilde;o de " & qtdAcao & " Registros ??"
                Else
                  vDtPagto = Date
                  vDtPagto = mid(vDtPagto,7,4) & "-" & mid(vDtPagto, 4,2) & "-" & mid(vDtPagto, 1,2)

                  %>
                  <hr />
                  <div class="col-auto">
                    <label for="dtbaixa" class="form-label">Data do Pagamento</label>
                    <% Response.Write("<input value='" & vDtPagto & "' type='date' class='form-control form-control-lg' id='dtbaixa' name='dtbaixa' placeholder='dd-mm-aaaa' required />") %>
                  </div>
                  <div class="col-auto">
                    <label for="fVrPago" class="form-label">Valor Pagamento</label>
                    <% Response.Write("<input class='form-control form-control-lg' type='text' value='" & "R$ " & FormatNumber(vrTotal,2) & "' id='fVrPago' name='fVrPago' onkeypress='return valorOnly(event);' required />") %>       
                  </div>
                  <%
                  If (tipoConf = "quitar") Then
                    peguntaAcao = "Confirma a Quita&ccedil;&atilde;o de " & qtdAcao & " Registros no Valor de R$ " & FormatNumber(vrTotal,2) & " ??"
                  End If
                End If
                %>
                <h4 style="margin-top: 1em; margin-bottom: 1em;"><% Response.Write(peguntaAcao) %></h4>

                <% Response.Write("<input type='hidden' name='tc' value='" & tipoConf & "'>") %>
                <% Response.Write("<input type='hidden' name='vrTot' value='" & vrTotal & "'>") %>
                <input type="hidden" name="ispostback" value="3">
                <button type="submit" class="btn btn-primary btn-sm">Confirmar</button>
                <a href='listacontapagar.asp' class="btn btn-secondary btn-sm">Cancelar</a>
              </form>
            </div>
          </div>
        </div>
        <%
      Else
        %>
        <div class="col-lg-12 col-md-12 col-sm-12 col-xs-12">
          <div class="card border-dark"> 
            <div class="card-header"><b>Lista de Contas a Pagar</b></div>
            <div class="card-body">
              <!-- <a class="btn btn-primary btn-sm" href="filtrarcpagar.asp" role="button">Filtrar</a> -->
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

                <div class="d-grid gap-2 d-md-block" style="margin-bottom: 1em;">
                  <form action="relcpagar.asp" Target="_self" method="post" name="form1" id="form1">
                    <% Response.Write("<input type='hidden' name='inicioSQL' value='" & strSqlInicio & "'>") %>
                    <% Response.Write("<input type='hidden' name='condicaoSQL' value='" & mySQLcondicao & "'>") %>
                    <% Response.Write("<input type='hidden' name='fimSQL' value='" & strSqlFim & "'>") %>
                    <% Response.Write("<input type='hidden' name='chequeLeg' value='" & legenda & "'>") %>
                    <input type="hidden" name="ispostback" value="0">
                    <button type="submit" class="btn btn-dark btn-sm">Imprimir</button>
                    <a class="btn btn-primary btn-sm" href="filtrarcpagar.asp" role="button">Filtrar</a>
                  </form>
                </div>
                <form action="listacontapagar.asp" method="post" name="form2" id="form2">
                  <div class="d-grid gap-2 d-md-block">
                    <input name="excluir" type="submit" id="excluir" class="btn btn-danger btn-sm" value="Excluir Selecionadas" />
                    <input name="quitar" type="submit" id="quitar" class="btn btn-secondary btn-sm" value="Quitar Selecionadas" />
                    <a href="inccontapagar.asp" class="btn btn-success btn-sm">Nova Conta</a>
                  </div>
                  <div>&nbsp;</div>
                  <table class="table table-sm table-light table-hover align-top">
                    <thead>
                      <tr>
                        <th scope="col" style="rowspan:2; width: 1%; background: mediumseagreen;">X</th>
                        <th scope="col" style="rowspan:2; background:mediumseagreen;">&nbsp;</th>
                        <th scope="col" style="rowspan:2; background:mediumseagreen;">&nbsp;</th>
                        <th scope="col" style="vertical-align: text-top; background: mediumseagreen;"><span style="color: brown;">Conta - &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Documento</span>
                          <br />Fornecedor -   Descri&ccedil;&atilde;o
                        </th>
                        <th scope="col" style="vertical-align: text-top; background: mediumseagreen;"><span style="color: brown;">Emiss&atilde;o - &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Vencimento</span></th>
                        <th scope="col" style="vertical-align: text-top; background: mediumseagreen; text-align: right;"><span style="color: brown;">Valor</span>
                          <%
                          If (yStatus = "P") Then
                            Response.Write("<br /><span style='color: black'>Pagamento</span>")
                          End If
                          %>
                        </th>
                      </tr>
                    </thead>
                    <tbody>
                      <% 
                      vrTotal = 0
                      For I = iUsuFirst to iUsuLast
                        idName = "i" & i
                        idDel = "id" & i
                        If (yStatus = "P") Then
                          vrTotal = vrTotal + dataUsu(10,I)
                        Else
                          vrTotal = vrTotal + dataUsu(3,I)
                        End If
                        
                        if dataUsu(4,I) = "A" then
                          situacao = "Aberto"
                        else
                          situacao = "Pago"
                        End If
                        response.write("<tr>")

                          Response.Write("<td style='width: 1%'>")
                            Response.Write("<input type='checkbox' id='" & idName & "' name='" & idName & "' />")
                          Response.Write("</td>")

                          Response.Write("<td style='width: 1%'>")
                            Response.Write("<a href='editacpagar.asp?acao=" & dataUsu(0,I) & "'><img src='img/editpage.png' width='16' height='16' /></a>")
                          Response.Write("</td>")

                          Response.Write("<td style='width: 1%'>")
                          If (yStatus <> "P") Then
                            Response.Write("<a href='baixarcpagar.asp?acao=" & dataUsu(0,I) & "'><img src='img/apply.png' width='16' height='16' /></a>")
                          Else
                            Response.Write("&nbsp;")
                          End If
                          Response.Write("</td>")

                          Response.Write("<td><span style='color: brown;'>" & dataUsu(7,I) & " - " & dataUsu(2,I) & "</span>")
                          Response.Write("<br />" & dataUsu(1,I) & " - " & dataUsu(8,I) & "</td>")

                          Response.Write("<td style='color: brown;'>" & dataUsu(5,I) & " - " & dataUsu(6,I) & "</td>")

                          Response.Write("<td style='color: brown; text-align: right;'>" & FormatNumber(dataUsu(3,I),2))
                          If (yStatus = "P") Then
                            Response.Write("<br /><span style='color: black'>" & dataUsu(9,I) & " - " & FormatNumber(dataUsu(10,I),2) & "</span>")
                          End If
                          Response.Write("</td>")
                          
                        Response.Write("</tr>")
                        Response.Write("<input type='hidden' id='" & idDel & "' name='" & idDel & "' value='" & dataUsu(0, i) & "' />")
                      Next
                      %>
                    </tbody>
                    <% Response.Write("<input type='hidden' name='qtdReg' value='" & iUsuLast & "'>") %>
                    <input type="hidden" name="ispostback" value="2">
                  </table>
                </form>
                <div class="text-end">
                  <p style="background:mediumseagreen; line-height: 50px; padding-right: 5px;"><span style="color: black; font-weight: bold;">TOTAL: <% Response.Write(FormatCurrency(vrTotal)) %></span></p>
                </div>
                <% 
              else %>
                <div class="text-center mt-5 mb-5 jumbotron">
                  <h5>Nenhuma <code>Conta a Pagar</code> registrada ainda.</h5>
                </div>
              <% end if %>
              <hr/>
              <div class="container text-end">
                <div class="row justify-content-end">
                  <div class="col-4" style="text-align: left;">
                    <form action="relcpagar.asp" Target="_self" method="post" name="form1" id="form1">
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
        <%
      End If %>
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
