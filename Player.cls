VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Player"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private pShape As Shape
Private pPasso As Integer

Public Sub Configurar(ByRef Shp As Shape, ByVal Passo As Integer)

    Set pShape = Shp
    pPasso = Passo

End Sub

Public Sub Mover(ByVal Direcao As String)

    If pShape Is Nothing Then Exit Sub

    Select Case UCase(Direcao)

        Case "ESQUERDA"

            If pShape.Left - pPasso >= Tela.Left Then
                pShape.Left = pShape.Left - pPasso
            End If

        Case "DIREITA"

            If pShape.Left + pShape.Width + pPasso <= Tela.Left + Tela.Width Then
                pShape.Left = pShape.Left + pPasso
            End If

    End Select

End Sub

