<!DOCTYPE html>
<html>

<head>
  <meta charset="iso-8859-1">
  <meta name="viewport"
        content="width=device-width, user-scalable=no, initial-scale=1.0, maximum-scale=1.0, minimum-scale=1.0">
  <meta http-equiv="X-UA-Compatible" content="ie=edge">
  <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.2.2/dist/css/bootstrap.min.css" rel="stylesheet" integrity="sha384-Zenh87qX5JnK2Jl0vWa8Ck2rdkQ2Bzep5IDxbcnCeuOxjzrPF/et3URy9Bv1WTRi" crossorigin="anonymous">
  <link rel="stylesheet" href="css/estilo.css">
  <!-- #INCLUDE FILE="setexclusivo.asp" -->
	<% 
  Response.Write("<title>" & title & " | Listar Pessoas</title>")
	LoggedIn = Session("loginID")
	iduscnx = Session("iducnx")
	Dim NomeUsu, fAceUsu, iUsuFirst, iUsuLast, idName, idDel, check, qRegistros, qErro, bExcluir
  Dim aErro

	' PEGAR O NOME DA PESSOA LOGADA

	If LoggedIn <> "" Then
		fAceUsu = "N"

		Set dConn = Server.CreateObject("ADODB.Connection")
		dConn.Open "PROVIDER=MICROSOFT.JET.OLEDB.4.0;DATA SOURCE=" & database_path

		'close db just in case

		Set dataRS = Server.CreateObject("ADODB.RecordSet")
		dataSQL="SELECT Id_06, Nome_06, AceUsu_06, Login_06 FROM Usuarios_06 where Ativo_06 = 'S' and id_06 = " & iduscnx & ";"

		dataRS.Open dataSQL, dConn, 1, 3
		contregistro = dataRS.recordcount
		if contregistro > 0 then
			data = dataRS.GetRows()
			NomeUsu = data(1,0)
			fAceUsu = data(2,0)
			
			'	Data is retrieved so close all connections
			dataRS.Close
			Set dataRS = Nothing

			dconn.close
			set dconn = nothing
			'Setup for array usage
			'		iRecFirst   = LBound(data, 2)
			'		iRecLast    = UBound(data, 2)
		end if
  End If
  If (fAceUsu = "S") Then

    qErro = 0
    Set aErro = CreateObject("Scripting.Dictionary")

    Set dConn = Server.CreateObject("ADODB.Connection")
    dConn.Open "PROVIDER=MICROSOFT.JET.OLEDB.4.0;DATA SOURCE=" & database_path

    if request.form("ispostback") = "" then
      Set dataRS = Server.CreateObject("ADODB.recordset")
      StrSQL = "SELECT id_04, FISJUR_04, Nome_04, Telefone_04, Celular_04, ATIVO_04 FROM PESSOAS_04 order by Nome_04;"

      dataRS.Open StrSQL, dConn, 1, 3
      contregistro = dataRS.recordcount

      if contregistro > 0 then
        dataUsu = dataRS.GetRows()
        iUsuFirst = LBound(dataUsu, 2)
        iUsuLast  = UBound(dataUsu, 2)
      end if

      dataRS.Close
      Set dataRS = Nothing
    Else


      'Response.Write("alert('TRATAR OS REGISTROS QUE SÃO RELACIONADOS A PESSOA'")



      If (request.form("ispostback") = "1") Then
        For i = 0 To Request.Form("qtdReg")
          idName = "i" & i
          idDel = "id" & i
          bExcluir = True
          if replace(Request.Form(idName), "'", "''") = "on" then
            Set dataRS = Server.CreateObject("ADODB.recordset")
            StrSQL="SELECT COUNT('id_08') as qtde FROM PAGAR_08 where PESSOAS_04_ID_04 = " & Request.Form(idDel) & ";"

            'Response.Write("<br />StrSQL: " & StrSQL)
            'Response.End
        
            dataRS.Open StrSQL, dConn, 1, 3

            qRegistros = dataRS("qtde")
            dataRS.Close
            Set dataRS = Nothing
            if qRegistros > 0 then
              bExcluir = False
              Set dataRS = Server.CreateObject("ADODB.recordset")
              StrSQL = "SELECT NOME_04 FROM Pessoas_04 WHERE ID_04 = " & request.form(idDel) & ";"
              dataRS.Open StrSQL, dConn, 1, 3
              'data = dataRS.GetRows()

              'Response.Write("<br />StrSQL: " & StrSQL)
              'Response.Write("<br />Nome_04: " & dataRS("nome_04"))
              'Response.End
        
              qErro = qErro + 1
              aErro.Add qErro, "Existe(m): " & qRegistros & " registros em contas a pagar. A pessoa " & dataRS("NOME_04") & " n&atilde;o foi exclu&iacute;da!"
              'Response.Write("<br /> qRegistros: " & qRegistros)
              'Response.Write("<br /> dataRS(0,0): " & dataRS("NOME_04"))
              'Response.Write("<br />Erro: Existe(m): " & qRegistros & " registros em cheques descontados. A pessoa " & dataRS("NOME_04") & " n&atilde;o foi exclu&iacute;da!")
              dataRS.Close
              Set dataRS = Nothing
            End If
            Set dataRS = Server.CreateObject("ADODB.recordset")
            StrSQL="SELECT COUNT('id_01') as qtde FROM CHEQUES_01 where PESSOAS_04_ID_04 = " & Request.Form(idDel) & ";"

            'Response.Write("<br />dataSQL: " & dataSQL)
            'Response.End
        
            dataRS.Open StrSQL, dConn, 1, 3
            'data = dataRS.GetRows()
            qRegistros = dataRS("qtde")
            dataRS.Close
            Set dataRS = Nothing
            if qRegistros > 0 then
              bExcluir = False
              Set dataRS = Server.CreateObject("ADODB.recordset")
              StrSQL = "SELECT NOME_04 FROM Pessoas_04 WHERE ID_04 = " & request.form(idDel) & ";"
              dataRS.Open StrSQL, dConn, 1, 3
              qErro = qErro + 1
              aErro.Add qErro, "Existe(m): " & qRegistros & " registros em cheques descontados. A pessoa " & dataRS("NOME_04") & " n&atilde;o foi exclu&iacute;da!"
              'Response.Write("<br /> qRegistros: " & qRegistros)
              'Response.Write("<br /> dataRS(0,0): " & data(0,0))
              'Response.Write("<br />Erro: Existe(m): " & qRegistros & " registros em cheques descontados. A pessoa " & dataRS("NOME_04") & " n&atilde;o foi exclu&iacute;da!")
              dataRS.Close
              Set dataRS = Nothing
            End If
            If (bExcluir) Then
              Set dataRS = Server.CreateObject("ADODB.recordset")
              StrSQL = "DELETE FROM Pessoas_04 WHERE ID_04 = " & request.form(idDel) & ";"
              dataRS.Open StrSQL, dConn, 1, 3
            end if
          end if
        Next
      End If
      Set dataRS = Server.CreateObject("ADODB.recordset")
      StrSQL = "SELECT id_04, FISJUR_04, Nome_04, Telefone_04, Celular_04, ATIVO_04 FROM PESSOAS_04 order by Nome_04;"

      dataRS.Open StrSQL, dConn, 1, 3
      contregistro = dataRS.recordcount

      if contregistro > 0 then
        dataUsu = dataRS.GetRows()
        iUsuFirst = LBound(dataUsu, 2)
        iUsuLast  = UBound(dataUsu, 2)
      end if

      dataRS.Close
      Set dataRS = Nothing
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
          <img src="./img/des_logo_250.png" height="45px" />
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
          <div class="card-header"><b>Lista de Pessoas</b></div>
          <div class="card-body">
            <% 'if request.form("ispostback") = "" then %>
              <%
              If (qErro > 0) Then
                chaveArray = aErro.Keys
                valorArray = aErro.Items
                For i = 0 To aErro.Count - 1 Step 1
                  response.write "<div class='alert alert-warning' role='alert' style='text-align: center;'>"
                    response.write valorArray(i)
                  response.write "</div>"
                Next
              End If

              %>
              <form action="listapessoas.asp" method="post" name="form1" id="form1">
                <div class="d-grid gap-2 d-md-block">
                  <button name="Enviar" type="submit" id="enviar" class="btn btn-primary">Excluir Selecionadas</button>
                  <a class="btn btn-outline-secondary" href="manutencao.asp" role="button">Voltar</a>
                </div>
                <div>&nbsp;</div>
                <table class="table table-light table-striped table-hover align-middle">
                  <thead>
                    <tr>
                      <th scope="col" style="width: 1%; background: mediumseagreen;">X</th>
                      <th scope="col" style="background:mediumseagreen;">&nbsp;</th>
                      <th scope="col" style="background:mediumseagreen;">Nome da Pessoa</th>
                      <th scope="col" style="background:mediumseagreen;">Telefone</th>
                      <th scope="col" style="background:mediumseagreen;">Celular</th>
                    </tr>
                  </thead>
                  <tbody>
                    <%
                    For i = iUsuFirst To iUsuLast
                      idName = "i" & i
                      idDel = "id" & i
                      Response.Write("<tr>")
                        Response.Write("<td style='width: 1%'>")
                          Response.Write("<input type='checkbox' id='" & idName & "' name='" & idName & "' />")
                        Response.Write("</td>")
                        'response.write("<a href='editarpessoa.asp?acao=" & dataUsu(0,I) & "' class='btn btn-outline-primary btn-sm'><img src='img/editpage.png' /></a>")
                        Response.Write("<td style='width: 1%'>")
                          Response.Write("<a href='editarpessoa.asp?acao=" & dataUsu(0,I) & "'><img src='img/editpage.png' width='16' height='16' /></a>")
                        Response.Write("</td>")
                        Response.Write("<td>")
                          Response.Write(dataUsu(2, i))
                        Response.Write("</td>")
                        Response.Write("<td>")
                          Response.Write(dataUsu(3, i))
                        Response.Write("</td>")
                        Response.Write("<td>")
                          Response.Write(dataUsu(4, i))
                        Response.Write("</td>")
                        Response.Write("<input type='hidden' id='" & idDel & "' name='" & idDel & "' value='" & dataUsu(0, i) & "' />")
                      Response.Write("</tr>")
                    Next
                    %>
                  </tbody>
                </table>
                <input type="hidden" name="ispostback" value="1">
                <% Response.Write("<input type='hidden' name='qtdReg' value='" & iUsuLast & "'>") %>
              </form>
              <%
            'Else
            '  If (qErro > 0) Then
            '    chaveArray = aErro.Keys
            '    valorArray = aErro.Items
            '    For i = 0 To aErro.Count - 1 Step 1
            '      response.write "<div class='alert alert-warning' role='alert' style='text-align: center;'>"
            '        response.write valorArray(i)
            '      response.write "</div>"
            '    Next
            '  End If
            'End If %>
          </div>
        </div>
      </div>
    </div>
  </div>
  <%
  End If
  %>
</body>
