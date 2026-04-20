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
  Response.Write("<title>" & title & " | Agenda Financeira</title>")
  LoggedIn = Session("loginID")
  iduscnx = Session("iducnx")
  Dim fAceUsu, iUsuFirst, iUsuLast, iDescFirst, iDescLast, iPreFirst, iPreLast, iPagFirst, iPagLast, I, J, descontado, predatado, pagar, dataAtual, dataConsulta, saldo
  Dim info_legenda, yDtInicio, yDtFim, sDtInicio, sDtFim, dataDesc, dataPre, dataPag, sDia, sUrl, tempDi, sUrlPer, dataRec, Receber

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
    if (fAceUsu = "S") then

      dataAtual = Date

      if request.form("ispostback") = "" then
        if Request.Form("dia") = "" then
          'info_legenda = "Dia: " & dataAtual
          info_legenda = "Todos em aberto (n&atilde;o quitado)"
          'yDtInicio = replace(dataAtual, "'", "''")
          'yDtInicio = mid(yDtInicio,7,4) & "-" & mid(yDtInicio, 4,2) & "-" & mid(yDtInicio, 1,2)
        Else
          'dataAtual = Request.Form("dia")
          'yDtInicio = replace(dataAtual, "'", "''")
          'sDia = mid(yDtInicio,9,2) & "-" & mid(yDtInicio, 6,2) & "-" & mid(yDtInicio, 1,4)
          'info_legenda = "Dia: " & sDia
        End if


        ' selecionar os registros de cheques descontados referente ao dia atual
        Set dataRS = Server.CreateObject("ADODB.recordset")
        ' StrSQL = "SELECT NOMECONTA_05, LIMITE_05, Sum(VALOR_01) AS Total FROM CONTA_05, CHEQUES_01 WHERE STATUS_01 = 'B' and ID_05 = CONTA_05_ID_05 and ATIVO_01 = 'S' GROUP BY NOMECONTA_05, LIMITE_05;"
        ' StrSQL = "SELECT Sum(VALOR_01) AS Total FROM CHEQUES_01 WHERE STATUS_01 = 'B' and ATIVO_01 = 'S' and DTBOMPARA_01 = #" & yDtInicio & "#;"
        StrSQL = "SELECT Sum(VALOR_01) AS Total FROM CHEQUES_01 WHERE STATUS_01 = 'B' and ATIVO_01 = 'S';"

        'Response.Write("StrSQL: " & StrSQL)
        'Response.End

        dataRS.Open StrSQL, dConn, 1, 3

        contregistro = dataRS.recordcount
        if contregistro > 0 then
          dataDesc = dataRS.GetRows()
          descontado = dataDesc(0,0)
        End If
        If IsNull(descontado) then
          descontado = 0
        End If
        dataRS.Close

        'Response.Write("<br />TOTAL LIBERADO NO DIA: " & dataDesc(0,0))
        'Response.End

        ' selecionar os registros de cheques pré-datados com vencimento ao dia atual
        Set dataRS = Server.CreateObject("ADODB.recordset")
        ' StrSQL = "SELECT Sum(VALOR_07) AS Total FROM CHPREDATA_07 WHERE STATUS_07 = 'A' and ATIVO_07 = 'S' and DTPREDATA_07 = #" & yDtInicio & "#;"
        StrSQL = "SELECT Sum(VALOR_07) AS Total FROM CHPREDATA_07 WHERE STATUS_07 = 'A' and ATIVO_07 = 'S';"
        dataRS.Open StrSQL, dConn, 1, 3
        contregistro = dataRS.recordcount
        if contregistro > 0 then
          dataPre = dataRS.GetRows()
          predatado = dataPre(0,0)
        End If
        If IsNull(predatado) then
          predatado = 0
        End If
        dataRS.Close

        ' selecionar os registros de contas a pagar com vencimento ao dia atual
        Set dataRS = Server.CreateObject("ADODB.recordset")
        ' StrSQL = "SELECT Sum(VALOR_08) AS Total FROM PAGAR_08 WHERE STATUS_08 = 'A' and ATIVO_08 = 'S' and VENCIMENTO_08 = #" & yDtInicio & "#;"
        StrSQL = "SELECT Sum(VALOR_08) AS Total FROM PAGAR_08 WHERE STATUS_08 = 'A' and ATIVO_08 = 'S';"
        dataRS.Open StrSQL, dConn, 1, 3
        contregistro = dataRS.recordcount

        if contregistro > 0 then
          dataPag = dataRS.GetRows()
          pagar = dataPag(0,0)
        End If
        If IsNull(pagar) then
          pagar = 0
        End If
        dataRS.Close

        ' selecionar os registros de contas a receber com vencimento ao dia atual
        Set dataRS = Server.CreateObject("ADODB.recordset")
        ' StrSQL = "SELECT Sum(VALOR_08) AS Total FROM PAGAR_08 WHERE STATUS_08 = 'A' and ATIVO_08 = 'S' and VENCIMENTO_08 = #" & yDtInicio & "#;"
        StrSQL = "SELECT Sum(VALOR_09) AS Total FROM RECEBER_09 WHERE STATUS_09 = 'A' and ATIVO_09 = 'S';"
        dataRS.Open StrSQL, dConn, 1, 3
        contregistro = dataRS.recordcount

        if contregistro > 0 then
          dataRec = dataRS.GetRows()
          Receber = dataRec(0,0)
        End If
        If IsNull(receber) then
          receber = 0
        End If
        dataRS.Close
      Else

        'Response.Write("<br />TOTAL LIBERADO NO DIA: " & descontado)
        'Response.Write("<br />TOTAL COMPENSADO PRE-DATADO NO DIA: " & predatado)
        'Response.Write("<br />TOTAL CONTAS A PAGAR NO DIA: " & pagar)
        'Response.End

        if (request.form("ispostback") = "semana") or (request.form("ispostback") = "mes") or (request.form("ispostback") = "periodo") then

          yDtInicio = replace(Request.Form("dtInicio"), "'", "''")
          yDtFim = replace(Request.Form("dtFim"), "'", "''")
          'Response.Write("<br />Atribuicao yDtInicio: " & yDtInicio)
          'Response.Write("<br />yDtFim: " & yDtFim)
          'Response.End
          sDtInicio = mid(yDtInicio,9,2) & "/" & mid(yDtInicio, 6,2) & "/" & mid(yDtInicio, 1,4)
          sDtFim = mid(yDtFim,9,2) & "/" & mid(yDtFim, 6,2) & "/" & mid(yDtFim, 1,4)
          info_legenda = "Semana: " & sDtInicio & " at&eacute; " & sDtFim

          ' selecionar os registros de cheques descontados referente ao dia atual
          Set dataRS = Server.CreateObject("ADODB.recordset")
          StrSQL = "SELECT Sum(VALOR_01) AS Total FROM CHEQUES_01 WHERE STATUS_01 = 'B' and ATIVO_01 = 'S' and DTBOMPARA_01 >= #" & yDtInicio & "# and DTBOMPARA_01 <= #" & yDtFim & "#;"

          'Response.Write("StrSQL: " & StrSQL)
          'Response.End

          dataRS.Open StrSQL, dConn, 1, 3

          contregistro = dataRS.recordcount
          if contregistro > 0 then
            dataDesc = dataRS.GetRows()
            descontado = dataDesc(0,0)
          End If
          If IsNull(descontado) then
            descontado = 0
          End If
          dataRS.Close

          'Response.Write("<br />TOTAL LIBERADO NO DIA: " & dataDesc(0,0))
          'Response.End

          ' selecionar os registros de cheques pré-datados com vencimento ao dia atual
          Set dataRS = Server.CreateObject("ADODB.recordset")
          StrSQL = "SELECT Sum(VALOR_07) AS Total FROM CHPREDATA_07 WHERE STATUS_07 = 'A' and ATIVO_07 = 'S' and DTPREDATA_07 >= #" & yDtInicio & "# and DTPREDATA_07 <= #" & yDtFim & "#;"
          dataRS.Open StrSQL, dConn, 1, 3
          contregistro = dataRS.recordcount
          if contregistro > 0 then
            dataPre = dataRS.GetRows()
            predatado = dataPre(0,0)
          End If
          If IsNull(predatado) then
            predatado = 0
          End If
          dataRS.Close

          ' selecionar os registros de contas a pagar com vencimento ao dia atual
          Set dataRS = Server.CreateObject("ADODB.recordset")
          StrSQL = "SELECT Sum(VALOR_08) AS Total FROM PAGAR_08 WHERE STATUS_08 = 'A' and ATIVO_08 = 'S' and VENCIMENTO_08 >= #" & yDtInicio & "# and VENCIMENTO_08 <= #" & yDtFim & "#;"
          dataRS.Open StrSQL, dConn, 1, 3
          contregistro = dataRS.recordcount

          if contregistro > 0 then
            dataPag = dataRS.GetRows()
            pagar = dataPag(0,0)
          End If
          If IsNull(pagar) then
            pagar = 0
          End If
          dataRS.Close

          ' selecionar os registros de contas a receber com vencimento ao dia atual
          Set dataRS = Server.CreateObject("ADODB.recordset")
          StrSQL = "SELECT Sum(VALOR_09) AS Total FROM RECEBER_09 WHERE STATUS_09 = 'A' and ATIVO_09 = 'S' and VENCIMENTO_09 >= #" & yDtInicio & "# and VENCIMENTO_09 <= #" & yDtFim & "#;"
          dataRS.Open StrSQL, dConn, 1, 3
          contregistro = dataRS.recordcount

          if contregistro > 0 then
            dataRec = dataRS.GetRows()
            receber = dataRec(0,0)
          End If
          If IsNull(receber) then
            receber = 0
          End If
          dataRS.Close

        Else
          If (request.form("ispostback") = "dia") Then
            if Request.Form("dia") = "" then
              info_legenda = "Dia: " & dataAtual
              yDtInicio = replace(dataAtual, "'", "''")
              yDtInicio = mid(yDtInicio,7,4) & "-" & mid(yDtInicio, 4,2) & "-" & mid(yDtInicio, 1,2)
            Else
              dataAtual = Request.Form("dia")
              yDtInicio = replace(dataAtual, "'", "''")
              sDia = mid(yDtInicio,9,2) & "-" & mid(yDtInicio, 6,2) & "-" & mid(yDtInicio, 1,4)
              info_legenda = "Dia: " & sDia
            End if


            ' selecionar os registros de cheques descontados referente ao dia atual
            Set dataRS = Server.CreateObject("ADODB.recordset")
            ' StrSQL = "SELECT NOMECONTA_05, LIMITE_05, Sum(VALOR_01) AS Total FROM CONTA_05, CHEQUES_01 WHERE STATUS_01 = 'B' and ID_05 = CONTA_05_ID_05 and ATIVO_01 = 'S' GROUP BY NOMECONTA_05, LIMITE_05;"
            StrSQL = "SELECT Sum(VALOR_01) AS Total FROM CHEQUES_01 WHERE STATUS_01 = 'B' and ATIVO_01 = 'S' and DTBOMPARA_01 = #" & yDtInicio & "#;"

            'Response.Write("StrSQL: " & StrSQL)
            'Response.End

            dataRS.Open StrSQL, dConn, 1, 3

            contregistro = dataRS.recordcount
            if contregistro > 0 then
              dataDesc = dataRS.GetRows()
              descontado = dataDesc(0,0)
            End If
            If IsNull(descontado) then
              descontado = 0
            End If
            dataRS.Close

            'Response.Write("<br />TOTAL LIBERADO NO DIA: " & dataDesc(0,0))
            'Response.End

            ' selecionar os registros de cheques pré-datados com vencimento ao dia atual
            Set dataRS = Server.CreateObject("ADODB.recordset")
            StrSQL = "SELECT Sum(VALOR_07) AS Total FROM CHPREDATA_07 WHERE STATUS_07 = 'A' and ATIVO_07 = 'S' and DTPREDATA_07 = #" & yDtInicio & "#;"
            dataRS.Open StrSQL, dConn, 1, 3
            contregistro = dataRS.recordcount
            if contregistro > 0 then
              dataPre = dataRS.GetRows()
              predatado = dataPre(0,0)
            End If
            If IsNull(predatado) then
              predatado = 0
            End If
            dataRS.Close

            ' selecionar os registros de contas a pagar com vencimento ao dia atual
            Set dataRS = Server.CreateObject("ADODB.recordset")
            StrSQL = "SELECT Sum(VALOR_08) AS Total FROM PAGAR_08 WHERE STATUS_08 = 'A' and ATIVO_08 = 'S' and VENCIMENTO_08 = #" & yDtInicio & "#;"
            dataRS.Open StrSQL, dConn, 1, 3
            contregistro = dataRS.recordcount

            if contregistro > 0 then
              dataPag = dataRS.GetRows()
              pagar = dataPag(0,0)
            End If
            If IsNull(pagar) then
              pagar = 0
            End If
            dataRS.Close

            ' selecionar os registros de contas a receber com vencimento ao dia atual
            Set dataRS = Server.CreateObject("ADODB.recordset")
            StrSQL = "SELECT Sum(VALOR_09) AS Total FROM RECEBER_09 WHERE STATUS_09 = 'A' and ATIVO_09 = 'S' and VENCIMENTO_09 = #" & yDtInicio & "#;"
            dataRS.Open StrSQL, dConn, 1, 3
            contregistro = dataRS.recordcount

            if contregistro > 0 then
              dataRec = dataRS.GetRows()
              receber = dataRec(0,0)
            End If
            If IsNull(receber) then
              receber = 0
            End If
            dataRS.Close
          End If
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
    <div class="row">
      <div class="col-lg-12 col-md-12 col-sm-12 col-xs-12">
        <div class="card border-dark">
          <div class="card-header"><b>Agenda Financeira</b></div>
          <div class="card-body">

            <div class="col-auto">
              <% sUrl = "filtraragenda.asp?acao=semanal&di=" & Request.Form("dtInicio") & "&df=" & Request.Form("dtFim")
              sUrlPer = "filtraragenda.asp?acao=periodo&di=" & Request.Form("dtInicio") & "&df=" & Request.Form("dtFim") %>
              <a class="btn btn-outline-secondary" href="filtraragenda.asp?acao=diaria" role="button">Dia</a>
              <% Response.Write("<a class='btn btn-outline-primary' href='" & sUrl & "' role='button'>Semana</a>") %>
              <a class="btn btn-outline-success" href="filtraragenda.asp?acao=mensal" role="button">M&ecirc;s</a>
              <% Response.Write("<a class='btn btn-outline-info' href='" & sUrlPer & "' role='button'>Per&iacute;odo</a>") %>
            </div>
            <div class="col-auto">
              <div class="inf-status">
                <% Response.Write(info_legenda) %>
              </div>
            </div>


            <table class="table table-sm table-light table-striped table-hover align-top" style="font-size: 1em;">
              <thead>
                <tr>
                    <th scope="col" style="text-align: right;">Descri&ccedil;&atilde;o</th>
                    <th scope="col" style="text-align: right;">Valor</th>
                </tr>
              </thead>
              <tbody>
                <tr>
                  <%
                    Response.Write("<td style='text-align: right;'>Cheques Descontados:</td>")
                    Response.Write("<td style='text-align: right;'>" & FormatCurrency(descontado,2) & "</td>")
                  %>
                </tr>
                <tr>
                  <%
                    Response.Write("<td style='text-align: right;'>Cheques Pr&eacute;-datato:</td>")
                    Response.Write("<td style='text-align: right;'>" & FormatCurrency(predatado,2) & "</td>")
                  %>
                </tr>
                <tr>
                  <%
                    Response.Write("<td style='text-align: right;'>Conta a Pagar:</td>")
                    Response.Write("<td style='text-align: right;'>" & FormatCurrency(pagar,2) & "</td>")
                  %>
                </tr>
                <tr>
                  <%
                    Response.Write("<td style='text-align: right;'>Conta a Receber:</td>")
                    Response.Write("<td style='text-align: right;'>" & FormatCurrency(receber,2) & "</td>")
                  %>
                </tr>
              </tbody>
            </table>
            <div class="text-end">
              <%
              'saldo = descontado-predatado-pagar
              ' FOI SOLICITADO EM 30/03/2023 QUE SERIA A SOMA DE DESCONTADO + PRE-DATADO + A PAGAR
              saldo = descontado + predatado + pagar
              'if saldo < 0 then
              '  Response.Write("<p class='inf-total back-danger'>SALDO: &nbsp;&nbsp;" & FormatCurrency(saldo) & "</p>")
              'Else
                Response.Write("<p class='inf-total back-primary'>TOTAL: &nbsp;&nbsp;" & FormatCurrency(saldo) & "</p>")
              'End If
              %>
            </div>
            <%

            ' DETALHE 

            Dim xData, xMatrix, saldoDia, qtdeDeDias, wDt
            Dim matrix()
            
            If ((Request.Form("ispostback") <> "dia") and (Request.Form("ispostback") <> "")) Then
              saldoDia = 0
              If (Request.Form("ispostback") = "semana") Then
                qtdeDeDias = 6
              Else
                qtdeDeDias = DateDiff("d",CDate(yDtInicio),CDate(yDtFim))
              End If

              'Response.Write("<br />qtdeDeDias: " & qtdeDeDias)
              'Response.End

              if qtdeDeDias = 6 then
                ReDim matrix(4, 6)
              Else
                If (qtdeDeDias = 27) Then
                  ReDim matrix(4, 27)
                Else
                  If (qtdeDeDias = 28) Then
                    ReDim matrix(4, 28)
                  Else
                    If (qtdeDeDias = 29) Then
                      ReDim matrix(4, 29)
                    Else
                      If (qtdeDeDias = 30) Then
                        ReDim matrix(4, 30)
                      Else
                        If (qtdeDeDias < 92) Then
                          ReDim matrix(4, 91)
                        Else
                          If ((qtdeDeDias > 91) and (qtdeDeDias < 184)) Then
                            ReDim matrix(4, 183)
                          Else
                            If (qtdeDeDias > 183) Then
                              erronumero = 1
                              infoerro = "M&aacute;ximo suportado s&atilde;o 184 dias, favor entrar com um per&iacute;odo menor."
                              response.write "<div class='alert alert-danger' role='alert' style='text-align: center;'>"
                              response.write infoerro
                              response.write "</div>"
                            End If
                          End If
                        End If
                      End If
                    End If
                  End If
                End If
              End If

              If (erronumero = 0) Then
                
                tempDi = yDtInicio
                for I = 0 to qtdeDeDias
                  If (I <> 0) Then
                    wDt = addDays(TempDi,1)
                  Else
                    wDt = yDtInicio
                  End If
                  
                  For J = 0 to 4
                    if J = 0 then
                      matrix(J,I) = mid(wDt,9,2) & "/" & mid(wDt, 6,2) & "/" & mid(wDt, 1,4)
                    Else
                      matrix(J,I) = 0.0
                    End If
                  Next
                Next

                Set dConn = Server.CreateObject("ADODB.Connection")
                dConn.Open "PROVIDER=MICROSOFT.JET.OLEDB.4.0;DATA SOURCE=" & database_path

                ' ATRIBUI VALORES DOS CHEQUES DESCONTADOS NA MATRIX

                Set dataRS = Server.CreateObject("ADODB.recordset")
                StrSQL = "SELECT DTBOMPARA_01, SUM(VALOR_01) FROM CHEQUES_01 WHERE STATUS_01 = 'B' and ATIVO_01 = 'S' and DTBOMPARA_01 >= #" & yDtInicio & "# and DTBOMPARA_01 <= #" & yDtFim & "# GROUP BY DTBOMPARA_01 order by dtbompara_01;"

                'Response.Write("<br />StrSQL: " & StrSQL)
                'Response.End

                dataRS.Open StrSQL, dConn, 1, 3

                contregistro = dataRS.recordcount
                if contregistro > 0 then
                  dataDesc = dataRS.GetRows()
                  iDescFirst = LBound(dataDesc, 2)
                  iDescLast  = UBound(dataDesc, 2)
                  For i = 0 To qtdeDeDias
                    xMatrix = CDate(matrix(0,I))
                    For J = iDescFirst to iDescLast
                      xData = CDate(dataDesc(0,J))
                      If xMatrix = xData then
                          matrix(1,I) = dataDesc(1,J)
                      End If
                    Next
                  Next
                End If
                dataRS.Close

                ' ATRIBUI VALORES DOS CHEQUES PRE-DATADOS NA MATRIX
                Set dataRS = Server.CreateObject("ADODB.recordset")
                StrSQL = "SELECT DTPREDATA_07, SUM(VALOR_07) FROM CHPREDATA_07 WHERE STATUS_07 = 'A' and ATIVO_07 = 'S' and DTPREDATA_07 >= #" & yDtInicio & "# and DTPREDATA_07 <= #" & yDtFim & "# GROUP BY DTPREDATA_07 order by DTPREDATA_07;"

                'Response.Write("<br />StrSQL: " & StrSQL)
                'Response.End

                dataRS.Open StrSQL, dConn, 1, 3

                contregistro = dataRS.recordcount
                if contregistro > 0 then
                  dataPre = dataRS.GetRows()
                  iPreFirst = LBound(dataPre, 2)
                  iPreLast  = UBound(dataPre, 2)
                  For i = 0 To qtdeDeDias
                    xMatrix = CDate(matrix(0,I))
                    For J = iPreFirst to iPreLast
                      xData = CDate(dataPre(0,J))
                      If xMatrix = xData then
                          matrix(2,I) = dataPre(1,J)
                      End If
                    Next
                  Next
                End If
                dataRS.Close

                ' ATRIBUI VALORES DAS CONTAS A PAGAR NA MATRIX
                Set dataRS = Server.CreateObject("ADODB.recordset")
                StrSQL = "SELECT VENCIMENTO_08, SUM(VALOR_08) FROM PAGAR_08 WHERE STATUS_08 = 'A' and ATIVO_08 = 'S' and VENCIMENTO_08 >= #" & yDtInicio & "# and VENCIMENTO_08 <= #" & yDtFim & "# GROUP BY VENCIMENTO_08 order by VENCIMENTO_08;"

                'Response.Write("<br />StrSQL: " & StrSQL)
                'Response.End

                dataRS.Open StrSQL, dConn, 1, 3

                contregistro = dataRS.recordcount
                if contregistro > 0 then
                  dataPag = dataRS.GetRows()
                  iPagFirst = LBound(dataPag, 2)
                  iPagLast  = UBound(dataPag, 2)
                  For i = 0 To qtdeDeDias
                    xMatrix = CDate(matrix(0,I))
                    For J = iPagFirst to iPagLast
                      xData = CDate(dataPag(0,J))
                      If xMatrix = xData then
                          matrix(3,I) = dataPag(1,J)
                      End If
                    Next
                  Next
                End If
                dataRS.Close

                ' ATRIBUI VALORES DAS CONTAS A RECEBER NA MATRIX
                Set dataRS = Server.CreateObject("ADODB.recordset")
                StrSQL = "SELECT VENCIMENTO_09, SUM(VALOR_09) FROM RECEBER_09 WHERE STATUS_09 = 'A' and ATIVO_09 = 'S' and VENCIMENTO_09 >= #" & yDtInicio & "# and VENCIMENTO_09 <= #" & yDtFim & "# GROUP BY VENCIMENTO_09 order by VENCIMENTO_09;"

                'Response.Write("<br />StrSQL: " & StrSQL)
                'Response.End

                dataRS.Open StrSQL, dConn, 1, 3

                contregistro = dataRS.recordcount
                if contregistro > 0 then
                  dataRec = dataRS.GetRows()
                  iRecFirst = LBound(dataRec, 2)
                  iRecLast  = UBound(dataRec, 2)

                  For i = 0 To qtdeDeDias
                    xMatrix = CDate(matrix(0,I))
                    For J = iRecFirst to iRecLast
                      xData = CDate(dataRec(0,J))
                      If xMatrix = xData then
                          matrix(4,I) = dataRec(1,J)
                      End If
                    Next
                  Next
                End If
                dataRS.Close

                dconn.close
                set dconn = nothing

                %>

                <table class="table table-sm table-light table-striped table-hover align-top">
                  <thead>
                    <tr>
                        <th scope="col" style="text-align: left;">Dia</th>
                        <th scope="col" style="text-align: right;">Descontado</th>
                        <th scope="col" style="text-align: right;">Pr&eacute;-Datado</th>
                        <th scope="col" style="text-align: right;">A Pagar</th>
                        <th scope="col" style="text-align: right;">A Receber</th>
                        <th scope="col" style="text-align: right;">Total</th>
                    </tr>
                  </thead>
                  <tbody>
                    <% 
                    For I = 0 to qtdeDeDias
                      If (matrix(1,I)+matrix(2,I)+matrix(3,I)+matrix(4,I) <> 0) Then
                        %>
                        <tr>
                          <%
                          For J = 0 to 4
                            if J = 0 then
                              Response.Write("<td style='text-align: left;'>" & matrix(J,I) & "</td>")
                            Else
                              Response.Write("<td style='text-align: right;'>" & FormatNumber(matrix(J,I),2) & "</td>")
                              ' SOLICITADO A SOMA DE TODOS, DESCONTADO + PRE-DATADO + A PAGAR - EM 30/03/2023
                              ' SOLICITADO NÃO SOMAR CONTAS A RECEBER - EM 10/04/2023
                              If (J <> 4) Then
                                saldoDia = saldoDia + matrix(J,I)
                              End If
                            End If
                          Next
                          Response.Write("<td style='text-align: right;'>" & FormatNumber(saldoDia,2) & "</td>")
                          %>
                        </tr>
                      <% End If
                    Next %>
                  </tbody>
                </table>
                <%
              End If
            End If
            %>
            <div class="text-end" style="padding: 1%;">
              <a class="btn btn-outline-secondary btn-sm" href="inicio.asp" role="button">Voltar</a>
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