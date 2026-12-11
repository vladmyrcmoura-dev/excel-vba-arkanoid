Attribute VB_Name = "OnClick_Event"
Sub Btn_Play_OnClick()
    Call LoopGame.OnGameLoop
    AtivarEspaco
End Sub
Sub Btn_Close_OnClick(): LoopGame.OnGame = False: End Sub
Public Sub AtivarEspaco()
    
    Application.OnKey " ", "PonteEspaco"

End Sub

Public Sub DesativarEspaco()

    Application.OnKey " "

End Sub

Public Sub PonteEspaco()

    OnGame = True
    Call GameTimer.StartTimer
    
End Sub
