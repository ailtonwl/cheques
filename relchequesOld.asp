<%@LANGUAGE="VBSCRIPT"%>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
	<% Response.Charset="ISO-8859-1" %>

<head>
<!-- <meta http-equiv="Content-Type" content="text/html; charset=utf-8" /> -->
<title>Criando PDF</title>
<!-- #INCLUDE FILE="setexclusivo.asp" -->

<%
Dim descStatus, dtDesc, dtBomPara, legConta, legStatus

LoggedIn = Session("loginID")
If LoggedIn <> "" Then

	qIdConta = request.QueryString("idconta")
	qIdStatus = Request.QueryString("idstatus")

	'response.write "<br>qIdConta: " & qIdConta
	'response.write "<br>qIdStatus: " & qIdStatus
	'response.end

	Set dConn = Server.CreateObject("ADODB.Connection")
	dConn.Open "PROVIDER=MICROSOFT.JET.OLEDB.4.0;DATA SOURCE=" & database_path

	'close db just in case


	if qIdConta <> 0 then
		if qIdStatus <> "X" then
			Set dataRS = Server.CreateObject("ADODB.recordset")
			StrSQL = "SELECT id_01, NOME_04, NUMERO_01, VALOR_01, STATUS_01, DTBOMPARA_01, NOMECONTA_05, DTDESCONTO_01, NOMEBANCO_02 " & _
							 "FROM CHEQUES_01, PESSOAS_04, CONTA_05, BANCOS_02 WHERE CHEQUES_01.ativo_01 = 'S' and ID_04 = PESSOAS_04_ID_04 and " & _
							 "CONTA_05_ID_05 = ID_05 and BANCOS_02_ID_02 = ID_02 and ID_05 = " & qIdConta & " and STATUS_01 = '" & qIdStatus & "' order by DTBOMPARA_01;"

			dataRS.Open StrSQL, dConn, 1, 3
			contregistro = dataRS.recordcount

			if contregistro > 0 then
				dataUsu = dataRS.GetRows()
				iUsuFirst = LBound(dataUsu, 2)
				iUsuLast  = UBound(dataUsu, 2)
			end if

			dataRS.Close
			Set dataRS = Nothing

		else

			Set dataRS = Server.CreateObject("ADODB.recordset")
			StrSQL = "SELECT id_01, NOME_04, NUMERO_01, VALOR_01, STATUS_01, DTBOMPARA_01, NOMECONTA_05, DTDESCONTO_01, NOMEBANCO_02 " & _
							 "FROM CHEQUES_01, PESSOAS_04, CONTA_05, BANCOS_02 WHERE CHEQUES_01.ativo_01 = 'S' and ID_04 = PESSOAS_04_ID_04 " & _
							 "and CONTA_05_ID_05 = ID_05 and BANCOS_02_ID_02 = ID_02 and ID_05 = " & qIdConta & " order by DTBOMPARA_01;"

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
	else
		if qIdStatus <> "X" then
			Set dataRS = Server.CreateObject("ADODB.recordset")
			StrSQL = "SELECT id_01, NOME_04, NUMERO_01, VALOR_01, STATUS_01, DTBOMPARA_01, NOMECONTA_05, DTDESCONTO_01, NOMEBANCO_02 " & _
							 "FROM CHEQUES_01, PESSOAS_04, CONTA_05, BANCOS_02 WHERE CHEQUES_01.ativo_01 = 'S' and ID_04 = PESSOAS_04_ID_04 " & _
							 "and CONTA_05_ID_05 = ID_05 and BANCOS_02_ID_02 = ID_02 and STATUS_01 = '" & qIdStatus & "' order by DTBOMPARA_01;"

			dataRS.Open StrSQL, dConn, 1, 3
			contregistro = dataRS.recordcount

			if contregistro > 0 then
				dataUsu = dataRS.GetRows()
				iUsuFirst = LBound(dataUsu, 2)
				iUsuLast  = UBound(dataUsu, 2)
			end if

			dataRS.Close
			Set dataRS = Nothing

		else

			Set dataRS = Server.CreateObject("ADODB.recordset")
			StrSQL = "SELECT id_01, NOME_04, NUMERO_01, VALOR_01, STATUS_01, DTBOMPARA_01, NOMECONTA_05, DTDESCONTO_01, NOMEBANCO_02 " & _
							 "FROM CHEQUES_01, PESSOAS_04, CONTA_05, BANCOS_02 WHERE CHEQUES_01.ativo_01 = 'S' and ID_04 = PESSOAS_04_ID_04 " & _
							 "and CONTA_05_ID_05 = ID_05 and BANCOS_02_ID_02 = ID_02 order by DTBOMPARA_01;"

			response.write "<br>StrSQL: " & StrSQL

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
	end if

	dconn.close
	set dconn = nothing

	if qIdConta = 0 then
		legConta = "TODAS"
	else
		legConta = dataUsu(6,0)
	End If

	if qIdStatus = "X" then
		legStatus = "TODOS"
	else
		if dataUsu(4,I) = "B" then
			legStatus = "DESCONTADO"
		else
			legStatus = "LIBERADO"
		End If
	End If

	'Response.Write "<br />"
	' Response.Write recordcount
	' response.end
End If

function ZeroData(data) 
	Dim dia, mes
	dia=day(data)
	mes= month(data)
	If dia<10 Then dia="0" & dia
	If mes<10 Then mes="0" & mes
	ZeroData = dia & "/" & mes & "/" & year(data) 
end function

'-----------------------------------------------------
'Function: HTMLDecode(ByVal EncodedString)
'Target: Decodes an HTML encoded string back into the original html code.
'Parameters: EncodedString
'Return: Boolean
'Author: Gabriel Froes - www.codigofonte.com.br
'-----------------------------------------------------
Function HTMLDecode(ByVal EncodedString)
	'Declarations
	Dim ret
	Dim i
	Dim fnum
	
	'Decoding
	ret = EncodedString
	ret = Replace( ret, "&quot;", chr(34) )
	ret = Replace( ret, "&lt;"  , chr(60) )
	ret = Replace( ret, "&gt;"  , chr(62) )
	ret = Replace( ret, "&" , chr(38) )
	ret = Replace( ret, "&nbsp;", chr(32) )
	For i = 1 to 255
		fnum = String(3 - Len(i), "0") & i
        ret = Replace( ret, "&#" & fnum & ";", chr( i ) )
	Next
	
	'Return
	HTMLDecode = ret
End Function
%>

</head>

<body>
<!--#include file="fpdf.asp"-->

<%
 
' tirei estas duas linha ailton 15/11/2021
' Dim imagem
' imagem = "cabcomprov.jpg"

Dim vrFormato, nrLinha, descricao, nomeDoBanco, totalLinhas, linhaRodape

'// criando o pdf
set pdf=CreateJsObject("FPDF")
 
'// aki poderemos adicionar várias funções como títulos padrões para todas as páginas numeração de páginas e etc.
 
'// montando o corpo do pdf, setando o tipo da folha, tipo de medida e o tamanho da folha
pdf.CreatePDF "P","mm","A4"
pdf.SetPath("fpdf/")
pdf.Open()

totalLinhas = 45
nrLinha = 0
vrtotal = 0
 
'// adcionando página
pdf.AddPage()
 
'// setando grossura da linha
pdf.SetLineWidth(0.4)
 
'// setando linhas, reapare que, as medidas são feitas em x1, y1, x2 e y2, començando no ponto inicial de x e y e finalizando nos mesmo.
'pdf.Line "7","110","201","110"
'// criamos aki uma linha horizontal, a linha pode ser feita de qualquer jeito, vertical, diagonal e td mais, somente setando os valores de x e y.
 
' posicao em milimetros
' tirei a linha abaixo ailton 15/11/2021
' pdf.Image imagem, 10, 15, 190, 25.06, "JPG", "http://www.workline.com.br/rotary/xxviiconf/cabcomprov.jpg"
 
' escrevendo um texto
'pdf.SetFont "Times","",12
'pdf.Text "150","155","Informações de Linha!"

'// setando fonte e tamanho
pdf.SetFont "Times","B",12
 
pdf.Cell 195,10, "LISTA DE CHEQUES",0,1,"C"
pdf.SetFont "Arial","",10
pdf.Cell 60,7, "CONTA: " & legConta,0,0,"L"
pdf.Cell 60,7, "STATUS: " & legStatus,0,0,"L"
pdf.Cell 70,7, "DATA: " & date(),0,1,"R"

pdf.Line "10","30","200","30"

pdf.SetFont "Arial","",08
pdf.Cell 1,5,"",0,1

pdf.Cell 19,5, "DESCONTO",0,0,"L"
pdf.Cell 23,5, "CONTA",0,0,"L"
pdf.Cell 19,5, "BOM PARA",0,0,"L"
pdf.Cell 18,5, "NR CH",0,0,"L"
pdf.Cell 23,5, "BANCO",0,0,"L"
pdf.Cell 47,5, "EMITENTE",0,0,"L"
pdf.Cell 20,5, "STATUS",0,0,"L"
pdf.Cell 21,5, "VALOR",0,1,"R"

pdf.Line "10","37","200","37"
pdf.Cell 1,2,"",0,1

For I = iUsuFirst To iUsuLast
  if dataUsu(4,I) = "B" then
		descStatus = "DESC"
	else
		descStatus = "LIB"
	End If

	dtDesc = replace(dataUsu(7,I), "'", "''")
	
	dtBomPara = replace(dataUsu(5,I), "'", "''")
	nomeDoBanco = dataUsu(8,I)

	vrtotal = vrtotal + dataUsu(03,I)
	vrFormato = FormatNumber(dataUsu(03, I),2)
	// Tam = len(vrFormato)
	// For J = Tam to 13
	//   vrFormato = " " & vrFormato
	// Next

	pdf.Cell 19,5, dtDesc,0,0,"L"
	pdf.Cell 23,5, dataUsu(6,I),0,0,"L"
	pdf.Cell 19,5, dtBomPara,0,0,"L"
	pdf.Cell 18,5, dataUsu(2,I),0,0,"L"
	pdf.Cell 23,5, nomeDoBanco,0,0,"L"
	pdf.Cell 47,5, dataUsu(1,I),0,0,"L"
	pdf.Cell 20,5, descStatus,0,0,"L"
	pdf.Cell 21,5, vrFormato,0,1,"R"

	nrLinha = nrLinha + 1
	if (nrLinha >= totalLinhas) then

		pdf.SetY(280)
		pdf.Cell 190,5, "PAGINA: " & pdf.PageNo(),0,1,"R"

		pdf.AddPage()
		nrLinha = 0
		'// setando fonte e tamanho
		pdf.SetFont "Times","B",12
		
		pdf.Cell 195,10, "LISTA DE CHEQUES",0,1,"C"
		pdf.SetFont "Arial","",10
		pdf.Cell 60,7, "CONTA: " & legConta,0,0,"L"
		pdf.Cell 60,7, "STATUS: " & legStatus,0,0,"L"
		pdf.Cell 70,7, "DATA: " & date(),0,1,"R"

		pdf.Line "10","30","200","30"

		pdf.SetFont "Arial","",08
		pdf.Cell 1,5,"",0,1

		pdf.Cell 19,5, "DESCONTO",0,0,"L"
		pdf.Cell 19,5, "BOM PARA",0,0,"L"
		pdf.Cell 18,5, "NR CH",0,0,"L"
		pdf.Cell 23,5, "BANCO",0,0,"L"
		pdf.Cell 61,5, "EMITENTE",0,0,"L"
		pdf.Cell 22,5, "STATUS",0,0,"L"
		pdf.Cell 28,5, "VALOR",0,1,"R"

		pdf.Line "10","37","200","37"
		pdf.Cell 1,2,"",0,1
	End If
Next

nrLinha = (nrLinha*5)+40
pdf.Line 10,nrLinha,200,nrLinha
pdf.Cell 1,5,"",0,1

vrFormato = FormatNumber(vrtotal,2)

pdf.Cell 190, 5, "VALOR TOTAL: " & vrFormato,0,1,"R"

pdf.SetY(280)

pdf.Cell 190,5, "PAGINA: " & pdf.PageNo(),0,1,"R"
 
// fechando o pdf

pdf.Close()
pdf.Output("listacheques.pdf")
%>
</body>
</html>
