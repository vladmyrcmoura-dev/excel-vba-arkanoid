Attribute VB_Name = "Ball_Movement"
' Variável global que guardará o objeto controlado pela classe
Public bClass As Ball_Class
Sub InitiateControlClassBall()
    Set bClass = New Ball_Class

    ' Dizemos à classe qual Shape ela deve controlar (Ex: "Retângulo 1")
    ' Altere para o nome real do seu objeto e defina o passo (ex: 10)
    bClass.Configurar ActiveSheet.Shapes("Ball"), 7
    
End Sub

