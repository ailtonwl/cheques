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
  <% Response.Write("<title>" & title & " | Acesso</title>") %>
</head>

<body background="img/pan3.jpg">

  <!-- INÍCIO DO CABEÇALHO -->

  <div class="container-fluid">
    <%
    'if already logged in then skip page.
    If Session("loginID") = "" Then
      xLogin = Request.queryString("l")
      xLogin = replace(xLogin,"'","''")
      
      %>
      <div class="container">
      <div class="row justify-content-end" style="padding-top: 2%;">
        <!-- <div class="col"> -->
         
          <div class="card text-bg-success" style="width: 22rem;">
            <img src="img/des_logo_250.png" class="card-img-top" alt="...">
            <div class="card-body">
              <%
              if xLogin = "senha_incorreta" then
                response.write "<div class='alert alert-warning' role='alert' style='text-align: center; font-weight: bold;'>"
                  response.write "Erro no Login ou Senha!"
                response.write "</div>"
              end if
              if xLogin = "login_inexistente" then
                response.write "<div class='alert alert-warning' role='alert' style='text-align: center; font-weight: bold;'>"
                  response.write "Usu&aacute;rio N&atilde;o Cadastrado!"
                response.write "</div>"
              end if
              %>

              <!--
              <div class="mb-3" style="color: yellow">
                <h3>Temporariamente em manuten&ccedil;&atildeo</h3>
              </div>
              -->

              <form action="login-action.asp" method="post">

                <div class="mb-3">
                  <label for="login" class="form-label">Usu&aacute;rio(a)</label>
                  <input type="text" class="form-control form-control-lg" id="login" name="login" maxlength="20" placeholder="Nome de Acesso" required />
                </div>
                <div class="mb-3">
                  <Label for="mynumber" class="visually-hidden">Senha</Label>
                  <input type="password" class="form-control form-control-lg" id="mynumber" name="mynumber" placeholder="Senha" required />
                </div>
                <div class="d-grid gap-2 col-12 mx-auto">
                  <button name="Enviar" type="submit" id="enviar" class="btn btn-primary">Entrar</button>
                </div>
              <input type="hidden" name="ispostback" value="1">
            </form>
          </div>
        </div>
        <div class="w-100"></div>
      
      <!-- </div> -->
      </div>
      <%
    else
      response.redirect("inicio.asp")
    End If
    %>
  </div>
  <script src="https://cdn.jsdelivr.net/npm/bootstrap@5.2.2/dist/js/bootstrap.bundle.min.js" integrity="sha384-OERcA2EqjJCMA+/3y+gxIOqMEjwtxJY7qPCqsdltbNJuaOe923+mo//f6V8Qbsw3" crossorigin="anonymous"></script>
</body>
</html>