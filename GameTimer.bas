Attribute VB_Name = "GameTimer"
Option Explicit

' API do windows pra conseguir rodar o timer no excel

Private TimerEmExecucao As Boolean

#If VBA7 Then
    Private Declare PtrSafe Function SetTimer Lib "user32" ( _
        ByVal hWnd As LongPtr, _
        ByVal nIDEvent As LongPtr, _
        ByVal uElapse As Long, _
        ByVal lpTimerFunc As LongPtr) As LongPtr

    Private Declare PtrSafe Function KillTimer Lib "user32" ( _
        ByVal hWnd As LongPtr, _
        ByVal uIDEvent As LongPtr) As Long
#Else
    Private Declare Function SetTimer Lib "user32" ( _
        ByVal hWnd As Long, _
        ByVal nIDEvent As Long, _
        ByVal uElapse As Long, _
        ByVal lpTimerFunc As Long) As Long

    Private Declare Function KillTimer Lib "user32" ( _
        ByVal hWnd As Long, _
        ByVal uIDEvent As Long) As Long
#End If

#If VBA7 Then
    Private Declare PtrSafe Function GetAsyncKeyState Lib "user32" ( _
        ByVal vKey As Long) As Integer
#Else
    Private Declare Function GetAsyncKeyState Lib "user32" ( _
        ByVal vKey As Long) As Integer
#End If

Public TimerID As LongPtr
Public speed As Long

Public Sub StartTimer()
    
    ' Exclui qualquer outro temporizador e devolve pra 0
    
    If TimerID <> 0 Then
        KillTimer 0, TimerID
        TimerID = 0
    End If

    speed = 30

    TimerID = SetTimer(0, 0, speed, AddressOf TimerCallback)

    If TimerID = 0 Then
        MsgBox "Não foi possível iniciar o temporizador."
    End If

End Sub

Public Sub StopTimer()

    If TimerID <> 0 Then
        KillTimer 0, TimerID
        TimerID = 0
    End If

End Sub

' Callback chamado pelo Windows (A funcionalidade do Timer)

Public Sub TimerCallback( _
    ByVal hWnd As LongPtr, _
    ByVal uMsg As Long, _
    ByVal idEvent As LongPtr, _
    ByVal dwTime As Long)

    On Error GoTo ErrorHandler

    If TimerEmExecucao Then Exit Sub

    TimerEmExecucao = True

    If OnGame = False Then GoTo Finalizar
    If bClass Is Nothing Then GoTo Finalizar
    
    'Atualiza os movimentos do player
    If GetAsyncKeyState(37) < 0 Then
        pClass.Mover "ESQUERDA"
    End If

    If GetAsyncKeyState(39) < 0 Then
        pClass.Mover "DIREITA"
    End If
    
    
    ' Verificador de colisoes (AABB)
    Dim i As Integer
    For i = 1 To 4
    
        bClass.Ball_MoveStep 0.25
        bClass.BallLimiter
    
        If GameOverPendente Then Exit For
    
        BrickGenerator.VerificarColisoes
    
        If DetectarColisao( _
            ActiveSheet.Shapes("Ball"), _
            ActiveSheet.Shapes("Player")) Then
    
            bClass.RebaterNoPlayer ActiveSheet.Shapes("Player")
    
        End If
    
    Next i
    
If GameOverPendente And Not GameOverAgendado Then

    GameOverAgendado = True

    Application.OnTime Now + TimeSerial(0, 0, 1), _
                       "ProcessarGameOver"

End If

Finalizar:

    TimerEmExecucao = False
    Exit Sub

ErrorHandler:

    Debug.Print "Erro: " & Err.Number & _
                " - " & Err.Description

    OnGame = False
    TimerEmExecucao = False

    StopTimer

End Sub


