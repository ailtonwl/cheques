<%@ LANGUAGE="VBSCRIPT" %>
<% option explicit %>
<!DOCTYPE html>
<html>

<head>
  <title>
    Teste do método window.confirm()
  </title>
  <meta charset="utf-8">
  <%
  Dim idName, idDel, I
  %>
</head>

<body>
  <p>Escolha itens da lista para removê-los:</p>
  <form action="testeconfirma.asp" method="post" name="form1" id="form1">
    <%
    For I = 0 to 3
      idName = "i" & i
      idDel = "id" & i
      Response.Write("<td style='width: 1%'>")
        Response.Write("<input type='checkbox' id='" & idName & "' name='" & idName & "' />")
      Response.Write("</td>")

      Response.Write("<td style='color: brown;'>" & idName & "</td>")
      Response.Write("<input type='hidden' id='" & idDel & "' name='" & idDel & "' value='" & dataUsu(0, i) & "' />")
    Next
    %>
    <input type="hidden" name="ispostback" value="2">
    <% Response.Write("<input type='hidden' name='qtdReg' value='3'>") %>
    <button name="Enviar" type="submit" id="enviar" class="btn btn-danger btn-sm" onclick=excluirItemSelecionado(qtdReg)>Excluir Selecionadas</button>
  </form>

    <script>
      function excluirItemSelecionado(qtdReg) {
        For i = 0 to qtdReg
        var idName = "i" + i
        var itens = document.getElementById("idName");
        if (itens.selectedIndex == -1) {
          alert("Selecione pelo menos um item na lista!");
          return;
        }
        var indice = itens.options[itens.selectedIndex].index;
        var itemSelecionado = itens.options[itens.selectedIndex].text;
        var resultado = confirm("Deseja excluir o item: " + itemSelecionado + " ?");
        if (resultado == true) {
          itens.removeChild(itens[indice]);
          alert("O item " + itemSelecionado + " será excluído da lista!");
        }
        else {
          alert("Você desistiu de excluir o item " + itemSelecionado + " da lista!");
        }
      }
    </script>
</body>

</html>