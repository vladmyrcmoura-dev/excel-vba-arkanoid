Attribute VB_Name = "Colision"
Public Function DetectarColisao(A As Shape, B As Shape) As Boolean

    DetectarColisao = _
        A.Left < B.Left + B.Width And _
        A.Left + A.Width > B.Left And _
        A.Top < B.Top + B.Height And _
        A.Top + A.Height > B.Top

End Function

