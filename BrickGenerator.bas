Attribute VB_Name = "BrickGenerator"
Option Explicit

Public Bricks As Collection

Public Sub InicializarBricks()

    Set Bricks = New Collection

End Sub

Public Sub GerarBricks()

    Dim L As Integer
    Dim C As Integer

    Dim NovoBrick As Brick
    Dim NovoShape As Shape

    Dim X As Single
    Dim Y As Single

    Dim Largura As Single
    Dim Altura As Single
    Dim Espaco As Single

    InicializarBricks

    Largura = 51
    Altura = 20
    Espaco = 5

    For L = 1 To 5

        For C = 1 To 13

            X = Tela.Left + 20 + (C - 1) * (Largura + Espaco)
            Y = Tela.Top + 20 + (L - 1) * (Altura + Espaco)

            Set NovoShape = ActiveSheet.Shapes.AddShape( _
                msoShapeRectangle, X, Y, Largura, Altura)

            NovoShape.Name = "Brick_" & L & "_" & C

            Set NovoBrick = New Brick

            NovoBrick.Configurar NovoShape, 3, L, C

            Bricks.Add NovoBrick

        Next C

    Next L

End Sub

Public Sub LimparBricks()

    Dim ws As Worksheet
    Dim i As Long
    Dim removidos As Long

    Set ws = ThisWorkbook.Worksheets("Game")

    Application.ScreenUpdating = False

    For i = ws.Shapes.Count To 1 Step -1

        If Left(ws.Shapes(i).Name, 6) = "Brick_" Then
            ws.Shapes(i).Delete
            removidos = removidos + 1
        End If

    Next i

    Application.ScreenUpdating = True

End Sub

Public Sub VerificarColisoes()

    Dim B As Brick
    Dim Bola As Shape
    Dim Tijolo As Shape

    If Bricks Is Nothing Then Exit Sub

    Set Bola = ActiveSheet.Shapes("Ball")

    For Each B In Bricks

        If B.Ativo Then

            Set Tijolo = B.ObterShape

            If Not Tijolo Is Nothing Then

                If DetectarColisao(Bola, Tijolo) Then

                    B.ReceberDano

                    bClass.bDirectionY = -bClass.bDirectionY

                    Exit For

                End If

            End If

        End If

    Next B

End Sub

