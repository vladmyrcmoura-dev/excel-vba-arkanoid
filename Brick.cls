VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Brick"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Private bShape As Shape

Public HP As Integer
Public MaxHP As Integer
Public Linha As Integer
Public Coluna As Integer
Public Ativo As Boolean

Public Sub Configurar(ByRef Shp As Shape, _
                      ByVal Vida As Integer, _
                      ByVal L As Integer, _
                      ByVal C As Integer)

    Set bShape = Shp

    HP = Vida
    MaxHP = Vida
    Linha = L
    Coluna = C

    Ativo = True

End Sub

Public Function ObterShape() As Shape

    If Not Ativo Then Exit Function
    If bShape Is Nothing Then Exit Function

    Set ObterShape = bShape

End Function

Public Sub ReceberDano()

    If Not Ativo Then Exit Sub

    HP = HP - 1
    
    AtualizarCor

    If HP <= 0 Then
        Destruir
    End If

End Sub

Public Sub Destruir()

    If Not Ativo Then Exit Sub

    Ativo = False

    If Not bShape Is Nothing Then
        bShape.Delete
        Set bShape = Nothing
    End If

End Sub
Private Sub AtualizarCor()

    If bShape Is Nothing Then Exit Sub

    Select Case HP

        Case 2
            bShape.Fill.ForeColor.RGB = RGB(240, 160, 40) ' Laranja

        Case 1
            bShape.Fill.ForeColor.RGB = RGB(240, 220, 60) ' Amarelo
    End Select

End Sub
