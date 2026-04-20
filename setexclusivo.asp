<meta charset="iso-8859-1">
<%
dim dConn, database_path, logincode, allow_html, dataSQL, data, StrSQL, login, Id, postback, dataBanco, dataPes, iBanFirst, iBanLast
dim loginlink, loglink, idu, idp, iduscnx, Nome, acao, consulta, contregistro, iRecFirst, iRecLast, dataRS, cRS2, fCpf, dataUsu
dim formpwd, loggedin, message, infoerro, dataConta, iConFirst, iConLast, erronumero, dataCon, title
'dim randomnumber1,randomnumber2,vnumber

'============== USER EDITABLE AREA ===================
'title of your guestbook.
title = "CHEQUE"

'set to "no" for no html, set to "yes" to allow html (not recommended!)
allow_html = "no"

'admin password
'logincode = "1954"

'leave as is, unless you want to move your database.
' esta � a linha original -> database_path = Server.MapPath("post.mdb")
' database_path = left(Server.mappath(Request.ServerVariables("PATH_INFO")),InstrRev(Server.mappath(Request.ServerVariables("PATH_INFO")),"\")) & ".\..\..\banco\BDCheques.mdb"

database_path = Server.mappath("../../banco/BDCheques.mdb")
'============== END USER EDITABLE AREA ===================

'FUNCTIONS
Function RemoveHTMLTags(sIn)
	Dim nCharPos, sOut, bInTag, sChar
	sOut = ""
	bInTag = False
	For nCharPos = 1 To Len(sIn)
		sChar = Mid(sIn, nCharPos, 1)
		If sChar = "<" Then
			bInTag = True
		End If
		If Not bInTag Then sOut = sOut & sChar
		If sChar = ">" Then
			bInTag = False
		End If
	Next
	RemoveHTMLTags = sOut
End Function

FUNCTION PreSubmit2(p_sTargetString)
     PreSubmit2 = REPLACE(p_sTargetString,"textarea","")
     PreSubmit2 = REPLACE(PreSubmit2,"%","&#37;")
     PreSubmit2 = REPLACE(PreSubmit2,"'","&#39;")
     PreSubmit2 = REPLACE(PreSubmit2,"""","&quot;")
	 PreSubmit2 = Trim(PreSubmit2)
END FUNCTION

Function corrigeValor(sValor)
  Dim novaOcorrencia, novoValor, j
  If not IsNumeric(sValor) Then sValor = "0" End If
  For j = 1 To Len(sValor)
    If (mid(sValor,j,1) = ",") Then
      If (not novaOcorrencia) then
        novaOcorrencia = True
        novoValor = novoValor & mid(sValor,j,1)
      End If
    Else
      novoValor = novoValor & mid(sValor,j,1)
    End If
  Next
  corrigeValor = 0 + novoValor
End Function


%>
