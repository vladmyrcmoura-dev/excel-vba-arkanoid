Attribute VB_Name = "LoopGame"
Public OnGame As Boolean
Public Tela As Range
Public GameOverPendente As Boolean
Public GameOverAgendado As Boolean

Sub OnGameLoop()

    Worksheets("Game").Activate
    
    GameOverPendente = False
    GameOverAgendado = False
    
    Call GameInterface.AtivarModoJogo

    Set Tela = Worksheets("Game").Range("E2:T32")

    Call ObjectCreator.CriarBotao("Player", 450, 500, 200, 25)
    Call ObjectCreator.CriarBotao("Ball", 400, 500, 20, 20)

    Call PlayerControl.InitiateControlClassPlayer
    Call Ball_Movement.InitiateControlClassBall
    Call BrickGenerator.GerarBricks
    
End Sub

Sub LimparObjetosJogo()

    Dim Shp As Shape
    Dim i As Long

    GameTimer.StopTimer
    
    OnGame = False
    
    Call BrickGenerator.LimparBricks
    
    PlayerControl.DesativarControleClasse

    ' Remove os objetos
    For i = ActiveSheet.Shapes.Count To 1 Step -1

        Set Shp = ActiveSheet.Shapes(i)

        If Shp.Name = "Player" Or Shp.Name = "Ball" _
        Or Shp.Name Like "Player*" Or Shp.Name Like "Ball*" Then

            Shp.Delete

        End If

    Next i
    
    ' Libera as referencias

    Set bClass = Nothing
    Set pClass = Nothing
    
    Call GameInterface.DesativarModoJogo

End Sub

Public Sub ProcessarGameOver()

    If Not GameOverPendente Then Exit Sub

    GameOverPendente = False
    GameOverAgendado = False

    On Error GoTo Finalizar

    MsgBox "Você perdeu!"

    Call LimparObjetosJogo

    Call OnGameLoop

Finalizar:

    GameOverAgendado = False

End Sub

