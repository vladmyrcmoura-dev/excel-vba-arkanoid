Attribute VB_Name = "PlayerControl"
' Variável global que guardará o objeto controlado pela classe
Public pClass As New Player

Sub InitiateControlClassPlayer()
    ' Dizemos à classe qual Shape ela deve controlar (Ex: "Retângulo 1")
    ' Altere para o nome real do seu objeto e defina o passo (ex: 10)
    pClass.Configurar ActiveSheet.Shapes("Player"), 6
    
    ' Ativa as teclas apontando para as macros de ponte abaixo
    Application.OnKey "{LEFT}", ""
    Application.OnKey "{RIGHT}", ""
    
End Sub
Sub DesativarControleClasse()
    ' Devolve as setas para o comportamento padrão do Excel
    Application.OnKey "{LEFT}"
    Application.OnKey "{RIGHT}"
End Sub

' --- MACROS PONTE (O OnKey precisa delas aqui) ---

 Sub PonteEsquerda(): pClass.Mover "ESQUERDA": End Sub
 Sub PonteDireita():  pClass.Mover "DIREITA":  End Sub

 


