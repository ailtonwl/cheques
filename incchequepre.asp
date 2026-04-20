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
  Response.Write("<title>" & title & " | Inclus&atilde;o Pr&eacute;-datado</title>")
  LoggedIn = Session("loginID")

  If LoggedIn <> "" Then

    '============IF IS A POST BACK============
    DIM fLogin, fNome, I, fNrCheque, fDescricao, fConta, fValor, fContaDes
    
    erronumero = 0

    Set dConn = Server.CreateObject("ADODB.Connection")
    dConn.Open "PROVIDER=MICROSOFT.JET.OLEDB.4.0;DATA SOURCE=" & database_path

    ' CARREGANDO AS CONTAS CADASTRADOS
    
    Set dataRS = Server.CreateObject("ADODB.recordset")
    StrSQL = "SELECT ID_05, NRCONTA_05, NOMECONTA_05 FROM CONTA_05 WHERE ATIVO_05 = 'S';"

    dataRS.Open StrSQL, dConn, 1, 3

    contregistro = dataRS.recordcount

    'response.write "<br> contegistro: " & contregistro
    'response.end

    if contregistro > 0 then
      dataConta = dataRS.GetRows()
      iConFirst = LBound(dataConta, 2)
      iConLast  = UBound(dataConta, 2)
    End If

    dataRS.Close
    Set dataRS = Nothing

    if contregistro < 1 then
      response.write "Nao e possivel cadastrar cheque sem nenhuma conta cadastrada."
      'response.end
    end if

    'dconn.close
    'set dconn = nothing

  if request.form("ispostback") = 1 then
      
      ' INSERINDO O CHEQUE NA TABELA CHPREDATA_07

      fDescricao = replace(request.form("descricao"), "'", "''")
      fNrCheque = replace(request.form("nrcheque"), "'", "''")
      fContaDes = request.form("contades")
      fValor = corrigeValor(request.form("valor"))

      Set dataRS = Server.CreateObject("ADODB.recordset")
      StrSQL = "CHPREDATA_07"
      dataRS.Open StrSQL, dConn, 1, 3
      dataRS.AddNew

      dataRS("CONTA_05_ID_05") = fContaDes
      dataRS("DESTINAT_07") = request.form("nome")
      dataRS("DESCR_07") = fDescricao
      dataRS("NRCHEQUE_07") = fNrCheque
      dataRS("VALOR_07") = cDbl(fValor)
      dataRS("DTEMISSAO_07") = request.form("dtemissao")
      dataRS("DTPREDATA_07") = request.form("dtpredatado")
      dataRS("STATUS_07") = "A"   ' A - ABERTO / P - PAGO
      dataRS("DTINC_07") = date()
      dataRS("ATIVO_07") = "S"

      dataRS.Update
      dataRS.Close
      Set dataRS = Nothing

      dconn.close
      set dconn = nothing

    end if ' request.form("ispostback") = 1

  end if ' LoggedIn
  %>
</head>

<body>

  <!-- INÍCIO DO CABEÇALHO -->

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
 
    <!-- FIM DO CABEÇALHO -->
  <% If LoggedIn <> "" Then %>
    <!-- aqui começa o formulário -->

    <div class="container mt-5">
      <div class="row">
        <div class="col-lg-12 col-md-12 col-sm-12 col-xs-12">
          <div class="card">
            <div class="card-body">
              <h5 class="card-title">Inclus&atilde;o de Cheque</h5>
              <p class="card-text">Complete o formul&aacute;rio abaixo para cadastrar um novo <code>Cheque</code>.</p>
              <% 
              if (request.form("ispostback") = "") then
                %>
                <form action="incchequepre.asp" method="post" name="form1" id="form1">
                  <div class="mb-3">
                    <label for="contades" class="form-label">conta</label>
                    <select name="contades" id="contades" class="form-select form-select-lg mb-3" aria-label="">
                      <option selected>Selecione a conta</option>
                      <% 
                      For I = iConFirst to iConLast 
                        response.Write("<option value='" & dataConta(0,I) & "'>" & dataConta(1,I) & " - " & dataConta(2,I) & "</option>")
                      Next 
                      %>
                    </select>
                  </div>
                  <div class="mb-3">
                    <label for="nome" class="form-label">Pago a</label>
                    <input type="text" class="form-control form-control-lg" id="nome" name="nome" maxlength="50" placeholder="Nome Completo" required />
                  </div>
                  <div class="mb-3">
                    <label for="descricao" class="form-label">Descri&ccedil;&atilde;o</label>
                    <input type="text" class="form-control form-control-lg" id="descricao" name="descricao" maxlength="50" />
                  </div>
                  <div class="mb-3">
                    <label for="nrcheque" class="form-label">N&uacute;mero do Cheque</label>
                    <input type="text" class="form-control form-control-lg" id="nrcheque" name="nrcheque" maxlength="15" />
                  </div>
                  <div class="mb-3">
                    <label for="valor" class="form-label">Valor do Cheque</label>
                    <input type="text" class="form-control form-control-lg" id="valor" name="valor" maxlength="20" onkeypress='return valorOnly(event);' />
                  </div>
                  <div class="mb-3">
                    <label for="dtemissao" class="form-label">Data de Emiss&atildeo</label>
                    <input type="date" class="form-control form-control-lg" id="dtemissao" name="dtemissao" placeholder="dd-mm-yyyy" value="" min="1997-01-01" max="2030-12-31">
                  </div>
                  <div class="mb-3">
                    <label for="dtpredatado" class="form-label">Bom Para</label>
                    <input type="date" class="form-control form-control-lg" id="dtpredatado" name="dtpredatado" placeholder="dd-mm-yyyy" value="" min="1997-01-01" max="2030-12-31">
                  </div>
                  <div class="d-grid gap-2 d-md-block">
                    <button name="Enviar" type="submit" id="enviar" class="btn btn-primary">Enviar</button>
                    <a class="btn btn-outline-secondary" href="listachequespre.asp" role="button">Listar</a>
                  </div>
                  <input type="hidden" name="ispostback" value="1">
                </form>
                <% 
              else
                if (erronumero <> 0) then
                  response.write "<div class='alert alert-warning' role='alert' style='text-align: center;'>"
                  response.write infoerro
                  response.write "</div>"
                else
                  response.write "<div class='alert alert-success' role='alert' style='text-align: center;'>"
                  response.write "Cheque Cadastrado Com Sucesso!!"
                  response.write "</div>"
                  response.write "<div class='d-grid gap-2'>"
                  response.write "<a class='btn btn-primary' href='listachequespre.asp' role='button'>Continuar</a>"
                  response.write "</div>"
                end if 
              End If
              %>
              <div style="height: 5%;">&nbsp;</div>
            </div>
          </div>
        </div>
      </div>
    </div>
  <% else %>
    <div class="text-center mt-5 mb-5 jumbotron">
      <h2 style="padding-bottom: 2%;">Seu acesso expirou.</h2>
      <a class="btn btn-primary" href="index.asp" role="button">Acessar Novamente</a>
    </div>

  <% End if ' LoggedIn 
  %>
  

  <div class="clear"></div>
  <div class="container" style="background-color: darkgreen; height:50px; margin-top: 1%; vertical-align:middle;">
    <p style="color:#FFFFFF; font-size:12px;  text-align:center; line-height:40px;">&copy;2022 Workline Inform&aacute;tica. Todos os direitos reservados.</p>
  </div>
  <script src="https://cdn.jsdelivr.net/npm/bootstrap@5.2.2/dist/js/bootstrap.bundle.min.js" integrity="sha384-OERcA2EqjJCMA+/3y+gxIOqMEjwtxJY7qPCqsdltbNJuaOe923+mo//f6V8Qbsw3" crossorigin="anonymous"></script>
  <script>
    function valorOnly(evt) {
    evt = (evt) ? evt : event;
    var charCode = (evt.charCode) ? evt.charCode : ((evt.keyCode) ? evt.keyCode : ((evt.which) ? evt.which : 0));
    var retorno = true;
    if (charCode < 44 || charCode > 57) {
        retorno = false;
    }
    if (charCode == 45 && charCode == 47) {
        retorno = false;
    }
    return retorno;
    }
  </script>
</body>
</html>