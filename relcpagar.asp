<%@LANGUAGE="VBSCRIPT"%>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
	<% Response.Charset="ISO-8859-1" %>

<head>
<!-- <meta http-equiv="Content-Type" content="text/html; charset=utf-8" /> -->
<title>Criando PDF</title>
<!-- #INCLUDE FILE="setexclusivo.asp" -->

<%
Dim descStatus, dtDesc, dtVencimento, legConta, legStatus, sqlInicio, sqlCondicao, sqlFim, legenda

LoggedIn = Session("loginID")
If LoggedIn <> "" Then

  sqlInicio = Request.Form("inicioSQL")
  sqlCondicao = Replace(Request.Form("condicaoSQL"), "*#", "'")
  sqlFim = Request.Form("fimSQL")
  legenda = Request.Form("chequeLeg")

	Set dConn = Server.CreateObject("ADODB.Connection")
	dConn.Open "PROVIDER=MICROSOFT.JET.OLEDB.4.0;DATA SOURCE=" & database_path

	'close db just in case

  Set dataRS = Server.CreateObject("ADODB.recordset")
  StrSQL = sqlInicio & sqlCondicao & sqlFim

  'Response.Write(StrSQL)
  'Response.End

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
 
pdf.Cell 195,10, "LISTA DE CONTAS A PAGAR",0,1,"C"
pdf.SetFont "Arial","",10
pdf.Cell 100,7, "FILTROS: ",0,0,"L"
pdf.Cell 90,7, "DATA DE EMISSAO: " & date(),0,1,"R"
pdf.Cell 120,7, legenda,0,1,"L"

pdf.Line "10","35","200","35"

pdf.SetFont "Arial","",08
pdf.Cell 1,5,"",0,1

pdf.Cell 41,5, "FORNECEDOR",0,0,"L"
pdf.Cell 41,5, "DESCRICAO",0,0,"L"
pdf.Cell 28,5, "CONTA",0,0,"L"
pdf.Cell 27,5, "NR DOC",0,0,"L"
pdf.Cell 17,5, "EMISSAO",0,0,"L"
pdf.Cell 17,5, "VENCIMENTO",0,0,"L"
pdf.Cell 20,5, "VALOR",0,1,"R"

pdf.Line "10","44","200","44"
pdf.Cell 1,2,"",0,1

For I = iUsuFirst To iUsuLast

    // ID_08, NOME_04, NRDOC_08, VALOR_08, STATUS_08, EMISSAO_08, VENCIMENTO_08, NOMECONTA_05, DESCRICAO_08, PAGTO_08


	dtEmissao = replace(dataUsu(5,I), "'", "''")
	
	dtVencimento = replace(dataUsu(6,I), "'", "''")
	nomeConta = dataUsu(7,I)
  fornecedor = mid(dataUsu(1,I),1,25)
  descricao = mid(dataUsu(8,I),1,25)
  nomeConta = mid(nomeConta,1,17)

	vrtotal = vrtotal + dataUsu(03,I)
	vrFormato = FormatNumber(dataUsu(03, I),2)
	// Tam = len(vrFormato)
	// For J = Tam to 13
	//   vrFormato = " " & vrFormato
	// Next

	pdf.Cell 41,5, fornecedor,0,0,"L"
  	pdf.Cell 41,5, descricao,0,0,"L"
	pdf.Cell 28,5, nomeConta,0,0,"L"
	pdf.Cell 27,5, dataUsu(2,I),0,0,"L"
  	pdf.Cell 17,5, dtEmissao,0,0,"L"
	pdf.Cell 17,5, dtVencimento,0,0,"L"
	pdf.Cell 20,5, vrFormato,0,1,"R"

	nrLinha = nrLinha + 1
	if (nrLinha >= totalLinhas) then

		pdf.SetY(280)
		pdf.Cell 190,5, "PAGINA: " & pdf.PageNo(),0,1,"R"

		pdf.AddPage()
		nrLinha = 0
		'// setando fonte e tamanho
		pdf.SetFont "Times","B",12
		
    pdf.Cell 195,10, "LISTA DE CONTAS A PAGAR",0,1,"C"
    pdf.SetFont "Arial","",10
    pdf.Cell 100,7, "FILTROS: ",0,0,"L"
    pdf.Cell 90,7, "DATA DE EMISSAO: " & date(),0,1,"R"
    pdf.Cell 120,7, legenda,0,1,"L"

    pdf.Line "10","35","200","35"

		pdf.SetFont "Arial","",08
		pdf.Cell 1,5,"",0,1

    pdf.Cell 41,5, "FORNECEDOR",0,0,"L"
    pdf.Cell 41,5, "DESCRICAO",0,0,"L"
    pdf.Cell 28,5, "CONTA",0,0,"L"
    pdf.Cell 27,5, "NR DOC",0,0,"L"
    pdf.Cell 17,5, "EMISSAO",0,0,"L"
    pdf.Cell 17,5, "VENCIMENTO",0,0,"L"
    pdf.Cell 20,5, "VALOR",0,1,"R"

		pdf.Line "10","44","200","44"
		pdf.Cell 1,2,"",0,1
	End If
Next

nrLinha = (nrLinha*5)+47
pdf.Line 10,nrLinha,200,nrLinha
pdf.Cell 1,5,"",0,1

vrFormato = FormatNumber(vrtotal,2)

pdf.Cell 190, 5, "VALOR TOTAL: " & vrFormato,0,1,"R"

pdf.SetY(280)

pdf.Cell 190,5, "PAGINA: " & pdf.PageNo(),0,1,"R"
 
// fechando o pdf

pdf.Close()
// pdf.Output("listacontaspagar.pdf")
pdf.Output(True)
Set pdf = Nothing
%>
</body>
</html>
