<%
dim dConn, database_path, logincode, loginadm, allow_html, dataSQL, dataParSQL, dataClubeSQL, dataCidSQL, dataCatSQL, active, errormsg, errormsg2
dim pagetitle, show_posts, loginlink, loginlinkx, remove, dataRS, dataPes, recordcount, iRecFirst, iRecLast, I
dim message, strSQL, cRS2, cRS3, formpwd, mySQL, minimum_length, loggedin, logoutlink
dim id, matricula, xopcao, formopcao
dim lang, date_text, message_text, ip_text, add_text, admin_text, logout_text, password_text, delete_text
dim empty_deleted_text, show_deleted_text, show_programa, show_active_text, show_todos_text, showdeleted, removetype, undelete_text, delimage
dim randomnumber1,randomnumber2,vnumber, consulta, xmatricula, infoerro, is_post
dim xxmatricula, ispost, iduscnx, NomeUsu, url_siga, xIdResp, xComp, nomearq

'============== USER EDITABLE AREA ===================
'title of your guestbook.
pagetitle = ".::  Demonstrativos Unimed - CDL Nova Serrana  ::."

'language
'english = en, german = ger, french = fr, brasil = br
lang = "br"

'admin password
logincode = "WORKLINE"
loginadm = "work1773"

'number of entries to show.
show_posts = "30"

'minimum length of post to be allowed.
minimum_length = 4

'set to "no" for no html, set to "yes" to allow html (not recommended!)
allow_html = "no"

'leave as is, unless you want to move your database.
' esta � a linha original -> database_path = Server.MapPath("post.mdb")
database_path = left(Server.mappath(Request.ServerVariables("PATH_INFO")),InstrRev(Server.mappath(Request.ServerVariables("PATH_INFO")),"\")) & ".\..\..\banco\BDCheques.mdb"
'============== END USER EDITABLE AREA ===================

'============== LANGUAGE SETTINGS ===================
'if there are better translations - please let me know.
if lang = "br" then
	date_text = "data"
	message_text = "Inscrições Realizadas"
	ip_text = "ip"
	delete_text = "Apagar"
	undelete_text = "recuperar"
	add_text = "Adicionar"
	admin_text = "Início"
	logout_text = "Desconectar"
	password_text = "Senha: "
	empty_deleted_text = "exclui itens apagados"
	show_deleted_text = "Itens apagados"
	show_active_text = "Últimas 99 inscrições"
	show_todos_text = "Todas inscrições"
	show_programa = "Programação da Conferência"
end if

if lang = "en" then
	date_text = "date"
	message_text = "Registration"
	ip_text = "ip"
	delete_text = "delete"
	undelete_text = "undelete"
	add_text = "add message"
	admin_text = "login"
	logout_text = "logout"
	password_text = "password"
	empty_deleted_text = "empty recycle bin"
	show_deleted_text = "show deleted items"
	show_active_text = "show active items"
end if

if lang = "fr" then
	date_text = "date"
	message_text = "Inscription"
	ip_text = "ip"
	delete_text = "effacement"
	add_text = "ajoutez le message"
	admin_text = "ouverture"
	logout_text = "d�connexion"
	password_text = "mot de passe"
	empty_deleted_text = "empty recycle bin"
	show_deleted_text = "show deleted items"
	show_active_text = "show active items"
end if

if lang = "ger" then
	date_text = "datum"
	message_text = "anmeldung"
	ip_text = "ip"
	delete_text = "l_schung"
	add_text = "addieren sie anzeige"
	admin_text = "logon"
	logout_text = "logout"
	password_text = "kennwort"
	empty_deleted_text = "empty recycle bin"
	show_deleted_text = "show deleted items"
	show_active_text = "show active items"
end if

if not IsNumeric(show_posts) then
	show_posts = "99"
end if
 
if not IsNumeric(minimum_length) then
	minimum_length = 1
end if

errormsg = "<h3>Error - Invalid Record</h3>"
errormsg2 = "<p class='required'>Entry size must be greater than " & minimum_length & " charcters.</p>"
'loginlink = "<p class='smalltext'><a href='logininsc.asp' title='" & admin_text & "'>" & admin_text & "</a>" & _
'" | <a href='http://www.workline.com.br/rotary' title='implementado por Workline Inform�tica Ltda'>livrodevisitas-asp</a>" & _
'" | <a href='http://www.rotary4770.org.br/?noticia/noticia,568' target='_blank' >" & show_programa & "</a></p>"
'logoutlink = "<p class='smalltext'><a href='logoutinsc.asp' title='" & logout_text & "'>" & logout_text & "</a>" & _
'" | <a href='postinsc.asp?showdeleted=2' title='" & show_todos_text & "'>" & show_todos_text & "</a>" & _
'" | <a href='postinsc.asp' title='" & show_active_text & "'>" & show_active_text & "</a>" & _
'" | <a href='postinsc.asp?showdeleted=1' title='" & show_deleted_text & "'>" & show_deleted_text & "</a>" & _
'" | <a href='http://www.rotary4770.org.br/?noticia/noticia,657' target='_blank' >" & show_programa & "</a></p>"_

' at� 2016
loginlink = "<span class='linktext'><p><a href='loginpre.asp' title='" & admin_text & "'>" & admin_text & "</a>" & _
" | <a href='postpreshow.asp?ID=2' title='Todas Pr�-Inscri��es'>Todas Pr�-Inscri��es - Ordem Alfab�tica</a>" & _
" | <a href='postpreshow.asp?ID=1' title='30 �ltimas Pr�-Inscri��es'>30 �ltimas Pr�-Inscri��es</a>" & _
" | <a href='.\..\pdfs\progxxviconf.pdf' target='_blank' >" & show_programa & "</a>" & _
" | <a href='http://www.workline.com.br' title='implementado por Workline Inform�tica Ltda' target='_blank'>WorkLine</a></p></span>"

' 2017
loginlinkx = "<span class='linktext'><p><a href='loginpre.asp' title='" & admin_text & "'>" & admin_text & "</a>" & _
" | <a href='postpreshow.asp?ID=2' title='Todas Pr�-Inscri��es'>Todas Pr�-Inscri��es</a>" & _
" | <a href='postpreshow.asp?ID=1' title='30 �ltimas Pr�-Inscri��es'>30 �ltimas Pr�-Inscri��es</a>" & _
" | <a href='postpreshow.asp?ID=3' title='Estat�stica Quantitativa Por Clube'>Estat�stica</a>" & _
" | <a href='.\..\pdfs\progxxviconf.pdf' target='_blank' >" & show_programa & "</a>"
'" | <a href='http://www.workline.com.br' title='implementado por Workline Inform�tica Ltda' target='_blank'>WorkLine</a></p></span>"

logoutlink=""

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
%>
