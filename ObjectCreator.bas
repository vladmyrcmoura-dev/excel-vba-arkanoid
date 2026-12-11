Attribute VB_Name = "ObjectCreator"
' Apaga os botões antigos do menu para não acumular lixo na tela
Sub LimparMenu()
    On Error Resume Next
    ActiveSheet.Shapes("BtnJogar").Delete
    ActiveSheet.Shapes("BtnSair").Delete
    On Error GoTo 0
End Sub

' Função padrão para criar qualquer botão do jogo
Sub CriarBotao(NomeBotao As String, yPos As Integer, xPos As Integer, BtnWidth As Integer, BtnHeight As Integer)
    Dim btn As Shape
    
    ' Cria um retângulo com cantos arredondados
    Set btn = ActiveSheet.Shapes.AddShape(msoShapeRoundedRectangle, xPos, yPos, BtnWidth, BtnHeight)
    
    ' Configura nome, cor e texto
    btn.Name = NomeBotao
    btn.Fill.ForeColor.RGB = RGB(40, 40, 40)
    btn.TextFrame.Characters.Text = TextoBotao
    btn.TextFrame.Characters.Font.Color = RGB(255, 255, 255)
    btn.TextFrame.Characters.Font.Size = 14
End Sub

