<% option explicit %>

<!DOCTYPE html>

<html>
<head>
  <title>Controle Banc&aacute;rio - Agenda Financeira</title>
  <meta charset="iso-8859-1">
  <meta http-equiv="X-UA-Compatible" content="IE=edge">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <meta name="description" content="" />
  <meta name="keywords" content="" />
  <meta name="author" content="por Ailton" />
  <link rel="icon" href="img/icon.png" type="image/x-icon">
  <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.2.2/dist/css/bootstrap.min.css" rel="stylesheet" integrity="sha384-Zenh87qX5JnK2Jl0vWa8Ck2rdkQ2Bzep5IDxbcnCeuOxjzrPF/et3URy9Bv1WTRi" crossorigin="anonymous">
  <link rel="stylesheet" href="css/estilo.css">

</head>
<body>
  <%
  Dim matrix(5,5), I, J, myString, newString, novaOcorrencia
  matrix(0,0) = "Descontado"
  matrix(0,1) = 2.2
  matrix(0,2) = 3.8
  matrix(0,3) = 1.5
  
  matrix(1,0) = "Pre-datado"
  matrix(1,1) = 14.6
  matrix(1,2) = 11.7
  matrix(1,3) = .5
  
  matrix(2,0) = "Contas a Pagar"
  matrix(2,1) = 6.2
  matrix(2,2) = 8.1
  matrix(2,3) = 4.9

  myString = "12,35,36"
  newString = ""
  novaOcorrencia = False

  For i = 1 To Len(myString)
    If (mid(myString,i,1) = ",") Then
      If (not novaOcorrencia) then
        novaOcorrencia = True
        newString = newString & mid(myString,i,1)
      End If
    Else
      newString = newString & mid(myString,i,1)
    End If
  Next
  %>
  <div class="container mt-5">
    <div class="row">
      <div class="col-lg-12 col-md-12 col-sm-12 col-xs-12">
        <div class="card border-dark">
          <div class="card-header"><b>Lista de Cheques Descontados</b></div>
          <div class="card-body">
            <div>
              <p>
                <% Response.Write("String original: " & myString & " - String nova: " & newString) %>
              </p>
            </div>
            <table class="table table-sm table-light table-striped table-hover align-top">
              <thead>
                <tr>
                  <th>Descontado</th>
                  <th>Pre-datado</th>
                  <th>Contas a Pagar</th>
                </tr>
              </thead>
              <tbody>
                <% for I = 1 to 3 %>
                  <tr>
                    <% for J = 0 to 2 %>
                      <td><% Response.Write(matrix(J,I)) %></td>
                    <% Next %>
                  </tr>
                <% Next %>
              </tbody>
            </table>
          </div>
        </div>
      </div>
    </div>
  </div>
</body>
</html>
