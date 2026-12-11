VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Ball_Class"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private bShape As Shape
Private bPasso As Integer

Public bDirectionY As Single
Public bDirectionX As Single

Private bVelocidade As Single


Public Sub Configurar(ByRef Shp As Shape, ByVal Passo As Integer)

    Set bShape = Shp

    bPasso = Passo
    bVelocidade = Passo * Sqr(2)

    bDirectionX = 1 / Sqr(2)
    bDirectionY = -1 / Sqr(2)

End Sub

Public Sub Ball_MoveStep(ByVal Fracao As Single)

    If bShape Is Nothing Then Exit Sub

    bShape.Left = bShape.Left + _
        (bVelocidade * bDirectionX * Fracao)

    bShape.Top = bShape.Top + _
        (bVelocidade * bDirectionY * Fracao)

End Sub
Public Sub BallLimiter()

    If bShape Is Nothing Then Exit Sub

    If bShape.Left <= Tela.Left Then
        bShape.Left = Tela.Left
        bDirectionX = Abs(bDirectionX)
    End If

    If bShape.Left + bShape.Width >= Tela.Left + Tela.Width Then
        bShape.Left = Tela.Left + Tela.Width - bShape.Width
        bDirectionX = -Abs(bDirectionX)
    End If

    If bShape.Top <= Tela.Top Then
        bShape.Top = Tela.Top
        bDirectionY = Abs(bDirectionY)
    End If

    If bShape.Top + bShape.Height >= Tela.Top + Tela.Height Then

        OnGame = False
        GameOverPendente = True

    End If

End Sub
Public Sub RebaterNoPlayer(ByRef pShape As Shape)
    
    If bShape Is Nothing Then Exit Sub

    ' Só rebate se estiver descendo
    If bDirectionY <= 0 Then Exit Sub

    Dim CentroPlayer As Single
    Dim CentroBola As Single
    Dim Impacto As Single

    CentroPlayer = pShape.Left + (pShape.Width / 2)
    CentroBola = bShape.Left + (bShape.Width / 2)

    ' Normaliza o ponto de impacto entre -1 e 1
    Impacto = (CentroBola - CentroPlayer) / (pShape.Width / 2)

    ' Impede valores fora dos limites
    If Impacto < -1 Then Impacto = -1
    If Impacto > 1 Then Impacto = 1
    
        
    Application.StatusBar = "Impacto: " & _
    Format(Impacto, "0.00") & _
    " | Direção X: " & Format(bDirectionX, "0.00")

    ' Define a nova direção
    Dim Angulo As Single
    
    Angulo = Impacto * (60 * 3.14159265358979 / 180)
    
    bDirectionX = Sin(Angulo)
    bDirectionY = -Cos(Angulo)

    ' Reposiciona a bola acima do Player
    bShape.Top = pShape.Top - bShape.Height

End Sub
