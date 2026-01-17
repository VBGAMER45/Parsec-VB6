Attribute VB_Name = "modGame"
Option Explicit

' Game Constants
Public Const GAME_TITLE As String = "PARSEC VB6 - Space Shooter"
Public Const VERSION As String = "1.0"

' Key codes not in VB6 constants
Public Const VK_SPACE As Integer = 32
Public Const VK_CTRL As Integer = 17

' Game difficulty settings
Public Type DifficultySettings
    EnemySpeedMultiplier As Single
    EnemyFireRate As Single
    FuelConsumption As Single
    AsteroidDensity As Integer
End Type

' High score entry
Public Type HighScoreEntry
    PlayerName As String * 10
    Score As Long
    Level As Integer
    DateAchieved As Date
End Type

' Global high scores (top 10)
Public HighScores(1 To 10) As HighScoreEntry

' Utility function to clamp a value between min and max
Public Function Clamp(Value As Single, MinVal As Single, MaxVal As Single) As Single
    If Value < MinVal Then
        Clamp = MinVal
    ElseIf Value > MaxVal Then
        Clamp = MaxVal
    Else
        Clamp = Value
    End If
End Function

' Linear interpolation
Public Function Lerp(Start As Single, Finish As Single, Amount As Single) As Single
    Lerp = Start + (Finish - Start) * Amount
End Function

' Check if two rectangles overlap (collision detection)
Public Function RectsOverlap(X1 As Single, Y1 As Single, W1 As Single, H1 As Single, _
                             X2 As Single, Y2 As Single, W2 As Single, H2 As Single) As Boolean
    RectsOverlap = Not (X1 + W1 < X2 Or X2 + W2 < X1 Or Y1 + H1 < Y2 Or Y2 + H2 < Y1)
End Function

' Check if point is inside rectangle
Public Function PointInRect(px As Single, py As Single, _
                            rx As Single, ry As Single, rw As Single, rh As Single) As Boolean
    PointInRect = (px >= rx And px <= rx + rw And py >= ry And py <= ry + rh)
End Function

' Distance between two points
Public Function Distance(X1 As Single, Y1 As Single, X2 As Single, Y2 As Single) As Single
    Distance = Sqr((X2 - X1) ^ 2 + (Y2 - Y1) ^ 2)
End Function

' Random number in range (inclusive)
Public Function RandomRange(MinVal As Integer, MaxVal As Integer) As Integer
    RandomRange = Int((MaxVal - MinVal + 1) * Rnd + MinVal)
End Function

' Random float in range
Public Function RandomFloat(MinVal As Single, MaxVal As Single) As Single
    RandomFloat = MinVal + (MaxVal - MinVal) * Rnd
End Function

' Format time as MM:SS
Public Function FormatTime(Seconds As Long) As String
    Dim m As Long, s As Long
    m = Seconds \ 60
    s = Seconds Mod 60
    FormatTime = Format(m, "00") & ":" & Format(s, "00")
End Function

' Load high scores from file
Public Sub LoadHighScores(FilePath As String)
    On Error GoTo ErrorHandler
    Dim FileNum As Integer
    Dim i As Integer

    FileNum = FreeFile
    Open FilePath For Input As #FileNum

    For i = 1 To 10
        If EOF(FileNum) Then Exit For
        Input #FileNum, HighScores(i).PlayerName, HighScores(i).Score, HighScores(i).Level
    Next i

    Close #FileNum
    Exit Sub

ErrorHandler:
    ' Initialize with empty scores if file doesn't exist
    For i = 1 To 10
        HighScores(i).PlayerName = "---"
        HighScores(i).Score = 0
        HighScores(i).Level = 0
    Next i
End Sub

' Save high scores to file
Public Sub SaveHighScores(FilePath As String)
    On Error Resume Next
    Dim FileNum As Integer
    Dim i As Integer

    FileNum = FreeFile
    Open FilePath For Output As #FileNum

    For i = 1 To 10
        Write #FileNum, HighScores(i).PlayerName, HighScores(i).Score, HighScores(i).Level
    Next i

    Close #FileNum
End Sub

' Check if score qualifies for high score list
Public Function IsHighScore(NewScore As Long) As Boolean
    IsHighScore = (NewScore > HighScores(10).Score)
End Function

' Add new high score and sort the list
Public Sub AddHighScore(PlayerName As String, NewScore As Long, NewLevel As Integer)
    Dim i As Integer, j As Integer
    Dim InsertPos As Integer

    ' Find insertion position
    InsertPos = 11
    For i = 1 To 10
        If NewScore > HighScores(i).Score Then
            InsertPos = i
            Exit For
        End If
    Next i

    ' Shift scores down
    If InsertPos <= 10 Then
        For j = 10 To InsertPos + 1 Step -1
            HighScores(j) = HighScores(j - 1)
        Next j

        ' Insert new score
        HighScores(InsertPos).PlayerName = Left$(PlayerName & "          ", 10)
        HighScores(InsertPos).Score = NewScore
        HighScores(InsertPos).Level = NewLevel
        HighScores(InsertPos).DateAchieved = Now
    End If
End Sub

' Get color based on heat percentage
Public Function GetHeatColor(HeatPercent As Single) As Long
    If HeatPercent < 50 Then
        GetHeatColor = RGB(0, 255, 0)           ' Green
    ElseIf HeatPercent < 75 Then
        GetHeatColor = RGB(255, 255, 0)         ' Yellow
    ElseIf HeatPercent < 90 Then
        GetHeatColor = RGB(255, 128, 0)         ' Orange
    Else
        GetHeatColor = RGB(255, 0, 0)           ' Red
    End If
End Function

' Wave announcement text
Public Function GetWaveText(WaveNum As Integer) As String
    Select Case WaveNum
        Case 1: GetWaveText = "SWOOPER WAVE APPROACHING!"
        Case 2: GetWaveText = "URBITE FIGHTERS INCOMING!"
        Case 3: GetWaveText = "LIGHT TRIANGULAR FIGHTERS!"
        Case 4: GetWaveText = "DRAMITE CRUISERS DETECTED!"
        Case 5: GetWaveText = "SAUCER SQUADRON ATTACK!"
        Case 6: GetWaveText = "BYNITE ASSAULT FORCE!"
        Case Else: GetWaveText = "ENEMY WAVE " & WaveNum
    End Select
End Function

' Enemy description text
Public Function GetEnemyDescription(EnemyType As Integer) As String
    Select Case EnemyType
        Case 1: GetEnemyDescription = "Swooper - Fast, non-firing"
        Case 2: GetEnemyDescription = "Urbite - Armed with twin lasers"
        Case 3: GetEnemyDescription = "LTF - Streamlined, fast"
        Case 4: GetEnemyDescription = "Dramite - Armed cruiser"
        Case 5: GetEnemyDescription = "Saucer - Attacks from both sides"
        Case 6: GetEnemyDescription = "Bynite - Invisible after hit"
        Case 7: GetEnemyDescription = "Killer Satellite - Bonus target"
        Case Else: GetEnemyDescription = "Unknown Enemy"
    End Select
End Function

' Main entry point
Public Sub Main()
    frmGame.Show
End Sub
