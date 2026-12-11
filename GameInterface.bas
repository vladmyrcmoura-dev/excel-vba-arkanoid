Attribute VB_Name = "GameInterface"
Option Explicit

Public Sub AtivarModoJogo()

    ' Ativa tela cheia
    Application.DisplayFullScreen = True

    ' Esconde a faixa de opções
    Application.ExecuteExcel4Macro _
        "SHOW.TOOLBAR(""Ribbon"",False)"

    ' Esconde elementos da aplicação
    Application.DisplayFormulaBar = False
    Application.DisplayStatusBar = False

    ' Esconde elementos da janela
    With ActiveWindow
        .DisplayWorkbookTabs = False
        .DisplayHeadings = False
        .DisplayGridlines = False
        .DisplayHorizontalScrollBar = False
        .DisplayVerticalScrollBar = False
    End With

End Sub


Public Sub DesativarModoJogo()

    ' Restaura a interface
    Application.DisplayFullScreen = False

    Application.ExecuteExcel4Macro _
        "SHOW.TOOLBAR(""Ribbon"",True)"

    Application.DisplayFormulaBar = True
    Application.DisplayStatusBar = True

    With ActiveWindow
        .DisplayWorkbookTabs = True
        .DisplayHeadings = True
        .DisplayGridlines = True
        .DisplayHorizontalScrollBar = True
        .DisplayVerticalScrollBar = True
    End With

End Sub

