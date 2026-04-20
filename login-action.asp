<%Option Explicit%>
<!-- #INCLUDE FILE="setexclusivo.asp" -->
<%
' Intercept all exceptions to display user-friendly error

if Request.Form("mynumber") = "" then
	response.redirect("index.asp?l=sem_senha")
End If

'set variables from form
FormPwd = Request.Form("mynumber")
FormPwd = replace(FormPwd,"'","''")
Login = Request.Form("login")
Login = replace(Login,"'","''")

dim fs,fo,tfile, texto_path, qtde, xDataHora, registrado, aData, aHora, nome_arquivo, log_data, log_login, log_idpessoa, log_ip, Linha, campo
Const ForReading = 1, ForWriting = 2, ForAppending = 8

texto_path = left(Server.mappath(Request.ServerVariables("PATH_INFO")),InstrRev(Server.mappath(Request.ServerVariables("PATH_INFO")),"\")) & ".\..\..\banco\"

Function FormataZero(Valor, Tamanho)
Dim zeros
	zeros = "0"
	do while len(zeros) < Tamanho
		zeros = zeros & "0"
	loop
	FormataZero = Right(zeros & Valor, Tamanho)
End Function

'run login or return to login page

Set dConn = Server.CreateObject("ADODB.Connection")
dConn.Open "PROVIDER=MICROSOFT.JET.OLEDB.4.0;DATA SOURCE=" & database_path

'close db just in case

Set dataRS = Server.CreateObject("ADODB.RecordSet")

	dataSQL="SELECT Login_06, Senha_06, id_06, Nome_06 FROM Usuarios_06 where Login_06 = '" & login & "';"
'	Response.Write(dataSQL)
'	Response.End()
dataRS.Open dataSQL, dConn, 1, 3
	contregistro = dataRS.recordcount
	if contregistro > 0 then
		data = dataRS.GetRows()
		'Data is retrieved so close all connections
    	dataRS.Close
	    Set dataRS = Nothing

		dconn.close
		set dconn = nothing
		'Setup for array usage
		iRecFirst   = LBound(data, 2)
		iRecLast    = UBound(data, 2)
	else
		response.redirect("index.asp?l=login_inexistente")
	end if


  if formpwd = data(1, iRecFirst) then
	  Session("LoginID") = data(0, iRecFirst) & "des"
  	iduscnx = data(2, iRecFirst)
	  iduscnx = replace(iduscnx,"'","''")
  	Session("iducnx") = iduscnx
  else
	  response.redirect("index.asp?l=senha_incorreta")
  End if

  aData = Split(date(),"/")
  aHora = Split(time(),":")
  xDataHora = aData(2) & aData(1) & aData(0) & aHora(0) & aHora(1) & aHora(2)
  
  nome_arquivo = "log_carlos.txt"
  log_data = xDataHora
  log_login = data(0, iRecFirst)
  log_idpessoa = data(2, iRecFirst)
  log_ip = Request.ServerVariables("REMOTE_ADDR")

  ' Cria o arquivo log_rci.txt  
  Set fs = Server.CreateObject("Scripting.FileSystemObject")
  Set fo = fs.GetFolder(texto_path)

  if not fs.FileExists(texto_path & nome_arquivo) then
        ' se não existe cria o arquivo
   	Set fs=Server.CreateObject("Scripting.FileSystemObject")
   	Set fo=fs.GetFolder(texto_path)
   	Set tfile=fo.CreateTextFile(nome_arquivo,false)  ' true - substitui arquivo existente
    
   	tfile.Close
   	set tfile=nothing
  End If
 	set fo=nothing
 	set fs=nothing

 	Set fs=CreateObject("Scripting.FileSystemObject")
  Set tfile=fs.OpenTextFile(texto_path & nome_arquivo,ForAppending)  
      
  campo = log_data
  do while len(campo) < 15
	  campo = campo & " "
  loop
  Linha = campo
  campo = log_login
  do while len(campo) < 30
	  campo = campo & " "
  loop
  Linha = Linha & campo
  campo = FormataZero(CStr(log_idpessoa),6)       'Id da Pessoa do Usuario
  Linha = Linha & campo
  campo = log_ip
  do while len(campo) < 30
	  campo = campo & " "
  loop
  Linha = Linha & campo

	tfile.WriteLine(Linha)

  tfile.Close
  set tfile=nothing
  set fo=nothing
  set fs=nothing
                
response.redirect("inicio.asp")
%>
