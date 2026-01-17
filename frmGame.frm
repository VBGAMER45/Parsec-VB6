VERSION 5.00
Begin VB.Form frmGame
   AutoRedraw      =   -1  'True
   BackColor       =   &H00000000&
   Caption         =   "PARSEC - Space Shooter"
   ClientHeight    =   7200
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   10800
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   480
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   720
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer tmrRefuel
      Enabled         =   0   'False
      Interval        =   50
      Left            =   1680
      Top             =   6600
   End
   Begin VB.Timer tmrEnemyFire
      Enabled         =   0   'False
      Interval        =   800
      Left            =   1200
      Top             =   6600
   End
   Begin VB.Timer tmrSpawn
      Enabled         =   0   'False
      Interval        =   2000
      Left            =   720
      Top             =   6600
   End
   Begin VB.Timer tmrGame
      Enabled         =   0   'False
      Interval        =   16
      Left            =   240
      Top             =   6600
   End
   Begin VB.PictureBox picGame
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      Height          =   6015
      Left            =   0
      ScaleHeight     =   397
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   717
      TabIndex        =   0
      Top             =   480
      Width           =   10815
   End
   Begin VB.Label lblMessage
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "Press SPACE to Start"
      BeginProperty Font
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FF00&
      Height          =   495
      Left            =   2400
      TabIndex        =   6
      Top             =   3120
      Width           =   6015
   End
   Begin VB.Label lblHighScore
      BackColor       =   &H00000000&
      Caption         =   "HIGH: 0"
      BeginProperty Font
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   375
      Left            =   8400
      TabIndex        =   5
      Top             =   60
      Width           =   2295
   End
   Begin VB.Label lblLives
      BackColor       =   &H00000000&
      Caption         =   "SHIPS: 3"
      BeginProperty Font
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF00FF&
      Height          =   375
      Left            =   6000
      TabIndex        =   4
      Top             =   60
      Width           =   1695
   End
   Begin VB.Label lblLevel
      BackColor       =   &H00000000&
      Caption         =   "LEVEL: 1"
      BeginProperty Font
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFF00&
      Height          =   375
      Left            =   3600
      TabIndex        =   3
      Top             =   60
      Width           =   1695
   End
   Begin VB.Label lblFuel
      BackColor       =   &H00000000&
      Caption         =   "FUEL: 100%"
      BeginProperty Font
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FF00&
      Height          =   375
      Left            =   1800
      TabIndex        =   2
      Top             =   60
      Width           =   1695
   End
   Begin VB.Label lblScore
      BackColor       =   &H00000000&
      Caption         =   "SCORE: 0"
      BeginProperty Font
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   60
      Width           =   1695
   End
   Begin VB.Label lblHeat
      BackColor       =   &H00000000&
      Caption         =   "LASER: OK"
      BeginProperty Font
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FF00&
      Height          =   375
      Left            =   120
      TabIndex        =   7
      Top             =   6720
      Width           =   10575
   End
End
Attribute VB_Name = "frmGame"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Windows API declarations for sound
Private Declare Function PlaySound Lib "winmm.dll" Alias "PlaySoundA" (ByVal lpszName As String, ByVal hModule As Long, ByVal dwFlags As Long) As Long
Private Declare Function Beep Lib "kernel32" (ByVal dwFreq As Long, ByVal dwDuration As Long) As Long
Private Declare Function mciSendString Lib "winmm.dll" Alias "mciSendStringA" (ByVal lpstrCommand As String, ByVal lpstrReturnString As String, ByVal uReturnLength As Long, ByVal hwndCallback As Long) As Long

' PlaySound flags
Private Const SND_ASYNC As Long = &H1
Private Const SND_NODEFAULT As Long = &H2
Private Const SND_MEMORY As Long = &H4
Private Const SND_FILENAME As Long = &H20000
Private Const SND_NOSTOP As Long = &H10

' Sound enabled flag
Private SoundEnabled As Boolean
Private SoundPath As String

' Player ship properties
Private PlayerX As Single
Private PlayerY As Single
Private PlayerSpeed As Single
Private PlayerWidth As Integer
Private PlayerHeight As Integer

' Movement flags
Private MoveUp As Boolean
Private MoveDown As Boolean
Private MoveLeft As Boolean
Private MoveRight As Boolean
Private Firing As Boolean

' Laser properties
Private LaserHeat As Single
Private LaserOverheated As Boolean
Private Const MAX_HEAT As Single = 100
Private Const HEAT_PER_SHOT As Single = 8
Private Const COOL_RATE As Single = 1.5

' Game state
Private GameRunning As Boolean
Private GameOver As Boolean
Private ShowTitleScreen As Boolean
Private Paused As Boolean
Private Score As Long
Private HighScore As Long
Private Lives As Integer
Private Level As Integer
Private Fuel As Single
Private Const MAX_FUEL As Single = 100

' Refuel thresholds tracking
Private RefuelAt75 As Boolean
Private RefuelAt50 As Boolean
Private RefuelAt20 As Boolean

' Lift speed (1-3)
Private LiftSpeed As Integer

' Enemy wave management
Private CurrentWave As Integer
Private EnemiesInWave As Integer
Private EnemiesDestroyed As Integer
Private WaveComplete As Boolean
Private AsteroidBelt As Boolean
Private RefuelingMode As Boolean
Private RefuelTunnelY As Single
Private RefuelTunnelHeight As Single
Private RefuelTunnelsPassed As Integer

' Bullets array
Private Type Bullet
    X As Single
    Y As Single
    Active As Boolean
    SpeedX As Single
    IsEnemy As Boolean
End Type

Private Bullets(1 To 50) As Bullet

' Enemies array
Private Type Enemy
    X As Single
    Y As Single
    Active As Boolean
    EnemyType As Integer
    Health As Integer
    SpeedX As Single
    SpeedY As Single
    CanFire As Boolean
    Visible As Boolean
    Width As Integer
    Height As Integer
End Type

Private Enemies(1 To 30) As Enemy

' Asteroids array
Private Type Asteroid
    X As Single
    Y As Single
    Active As Boolean
    SpeedX As Single
    Size As Integer
End Type

Private Asteroids(1 To 100) As Asteroid

' Stars for background
Private Type Star
    X As Single
    Y As Single
    Speed As Single
    Brightness As Integer
End Type

Private Stars(1 To 100) As Star

' Explosion particles for animations
Private Type ExplosionParticle
    X As Single
    Y As Single
    VelX As Single
    VelY As Single
    Life As Integer
    MaxLife As Integer
    Size As Single
    Color As Long
    Active As Boolean
End Type

Private Explosions(1 To 200) As ExplosionParticle

' Fuel pickup
Private Type FuelPickup
    X As Single
    Y As Single
    Width As Integer
    Height As Integer
    Active As Boolean
End Type

Private FuelIcon As FuelPickup

' Mountain terrain for cave
Private Type MountainPeak
    X As Single
    Height As Single
End Type

Private Mountains(1 To 50) As MountainPeak
Private CaveCeilingY As Single
Private CaveFloorY As Single

' Ground structures (towers, domes, antennas)
Private Type GroundStructure
    X As Single
    StructureType As Integer  ' 1=tower, 2=dome, 3=antenna, 4=building, 5=tree
    Height As Single
    Width As Single
End Type

Private Structures(1 To 15) As GroundStructure
Private GroundY As Single  ' Y position of ground line
Private Const GROUND_HEIGHT As Integer = 25  ' Height of ground strip
Private Const SCROLL_SPEED As Single = 2  ' Ground scroll speed

' Cave scrolling for refueling
Private CaveScrollX As Single  ' X position of cave entrance (scrolls from right)
Private CaveWidth As Single    ' Width of the cave section
Private CaveEntering As Boolean  ' True when flying into cave
Private CaveExiting As Boolean   ' True when flying out of cave
Private Const CAVE_SECTION_WIDTH As Single = 800  ' How wide the cave section is

' Structure type constants
Private Const STRUCT_TOWER As Integer = 1
Private Const STRUCT_DOME As Integer = 2
Private Const STRUCT_ANTENNA As Integer = 3
Private Const STRUCT_BUILDING As Integer = 4
Private Const STRUCT_TREE As Integer = 5

' Enemy type constants
Private Const ENEMY_SWOOPER As Integer = 1
Private Const ENEMY_URBITE As Integer = 2
Private Const ENEMY_LTF As Integer = 3
Private Const ENEMY_DRAMITE As Integer = 4
Private Const ENEMY_SAUCER As Integer = 5
Private Const ENEMY_BYNITE As Integer = 6
Private Const ENEMY_SATELLITE As Integer = 7

' Colors for levels
Private LevelColors(1 To 10) As Long

' Next extra life threshold
Private NextExtraLife As Long

' High score file path
Private HighScoreFile As String

' ============================================
' SOUND EFFECT PROCEDURES
' ============================================

Private Sub PlayLaserSound()
    If Not SoundEnabled Then Exit Sub
    ' High-pitched short beep for laser
    Beep 1800, 30
End Sub

Private Sub PlayExplosionSound()
    If Not SoundEnabled Then Exit Sub
    ' Low rumbling sound for explosion
    Beep 150, 80
    Beep 100, 60
End Sub

Private Sub PlayEnemyHitSound()
    If Not SoundEnabled Then Exit Sub
    ' Mid-range hit sound
    Beep 600, 40
End Sub

Private Sub PlayEnemyDestroyedSound()
    If Not SoundEnabled Then Exit Sub
    ' Descending tone for enemy destroyed
    Beep 800, 30
    Beep 500, 30
    Beep 300, 50
End Sub

Private Sub PlayPlayerDeathSound()
    If Not SoundEnabled Then Exit Sub
    ' Dramatic death sound
    Beep 400, 50
    Beep 300, 50
    Beep 200, 80
    Beep 100, 150
End Sub

Private Sub PlayExtraLifeSound()
    If Not SoundEnabled Then Exit Sub
    ' Ascending happy tone
    Beep 523, 80  ' C5
    Beep 659, 80  ' E5
    Beep 784, 80  ' G5
    Beep 1047, 150 ' C6
End Sub

Private Sub PlayRefuelSound()
    If Not SoundEnabled Then Exit Sub
    ' Refueling bubbling sound
    Beep 200, 20
    Beep 250, 20
End Sub

Private Sub PlayRefuelCompleteSound()
    If Not SoundEnabled Then Exit Sub
    ' Completion fanfare
    Beep 523, 60
    Beep 659, 60
    Beep 784, 100
End Sub

Private Sub PlayAsteroidDestroyedSound()
    If Not SoundEnabled Then Exit Sub
    ' Crunch sound
    Beep 300, 25
    Beep 200, 25
End Sub

Private Sub PlayWaveCompleteSound()
    If Not SoundEnabled Then Exit Sub
    ' Victory jingle
    Beep 523, 50
    Beep 587, 50
    Beep 659, 50
    Beep 784, 100
End Sub

Private Sub PlayGameOverSound()
    If Not SoundEnabled Then Exit Sub
    ' Sad descending tone
    Beep 400, 100
    Beep 350, 100
    Beep 300, 100
    Beep 250, 200
    Beep 200, 300
End Sub

Private Sub PlayStartGameSound()
    If Not SoundEnabled Then Exit Sub
    ' Exciting start
    Beep 262, 60  ' C4
    Beep 330, 60  ' E4
    Beep 392, 60  ' G4
    Beep 523, 120 ' C5
End Sub

Private Sub PlayEnemyFireSound()
    If Not SoundEnabled Then Exit Sub
    ' Enemy laser - different tone
    Beep 400, 25
End Sub

Private Sub PlayOverheatWarningSound()
    If Not SoundEnabled Then Exit Sub
    ' Warning beep
    Beep 1000, 50
End Sub

Private Sub PlayLevelUpSound()
    If Not SoundEnabled Then Exit Sub
    ' Level up fanfare
    Beep 523, 80
    Beep 659, 80
    Beep 784, 80
    Beep 1047, 80
    Beep 1319, 150
End Sub

Private Sub PlayFuelCollectSound()
    If Not SoundEnabled Then Exit Sub
    ' Fuel pickup sound
    Beep 600, 50
    Beep 800, 50
    Beep 1000, 80
End Sub

' ============================================
' EXPLOSION ANIMATION PROCEDURES
' ============================================

Private Sub CreateExplosion(X As Single, Y As Single, Size As Integer, BaseColor As Long)
    Dim i As Integer
    Dim j As Integer
    Dim NumParticles As Integer
    Dim Angle As Single
    Dim Speed As Single

    NumParticles = 8 + Size * 2
    If NumParticles > 20 Then NumParticles = 20

    For j = 1 To NumParticles
        ' Find empty slot
        For i = 1 To 200
            If Not Explosions(i).Active Then
                With Explosions(i)
                    .Active = True
                    .X = X + (Rnd - 0.5) * Size
                    .Y = Y + (Rnd - 0.5) * Size

                    ' Random direction
                    Angle = Rnd * 6.28318
                    Speed = 1 + Rnd * 4
                    .VelX = Cos(Angle) * Speed
                    .VelY = Sin(Angle) * Speed

                    .MaxLife = 15 + Int(Rnd * 15)
                    .Life = .MaxLife
                    .Size = 2 + Rnd * 4

                    ' Vary color for fire effect
                    Select Case Int(Rnd * 4)
                        Case 0: .Color = RGB(255, 255, 0)   ' Yellow
                        Case 1: .Color = RGB(255, 200, 0)  ' Orange-yellow
                        Case 2: .Color = RGB(255, 100, 0)  ' Orange
                        Case 3: .Color = RGB(255, 50, 0)   ' Red-orange
                    End Select
                End With
                Exit For
            End If
        Next i
    Next j

    ' Play explosion sound
    PlayExplosionSound
End Sub

Private Sub UpdateExplosions()
    Dim i As Integer

    For i = 1 To 200
        If Explosions(i).Active Then
            With Explosions(i)
                ' Update position
                .X = .X + .VelX
                .Y = .Y + .VelY

                ' Slow down
                .VelX = .VelX * 0.95
                .VelY = .VelY * 0.95

                ' Add gravity
                .VelY = .VelY + 0.1

                ' Shrink
                .Size = .Size * 0.95

                ' Decrease life
                .Life = .Life - 1
                If .Life <= 0 Then
                    .Active = False
                End If
            End With
        End If
    Next i
End Sub

Private Sub DrawExplosions()
    Dim i As Integer
    Dim Alpha As Single
    Dim DrawColor As Long
    Dim r As Integer, g As Integer, b As Integer

    For i = 1 To 200
        If Explosions(i).Active Then
            With Explosions(i)
                ' Fade out based on life
                Alpha = .Life / .MaxLife

                ' Extract RGB and apply fade
                r = (.Color And &HFF&) * Alpha
                g = ((.Color And &HFF00&) \ 256) * Alpha
                b = ((.Color And &HFF0000) \ 65536) * Alpha
                DrawColor = RGB(r, g, b)

                ' Draw particle as filled circle
                If .Size > 1 Then
                    picGame.Circle (.X, .Y), .Size, DrawColor
                    picGame.Circle (.X, .Y), .Size * 0.5, RGB(255, 255, 200)
                Else
                    picGame.PSet (.X, .Y), DrawColor
                End If
            End With
        End If
    Next i
End Sub

Private Sub ClearExplosions()
    Dim i As Integer
    For i = 1 To 200
        Explosions(i).Active = False
    Next i
End Sub

' ============================================
' TERRAIN AND CAVE PROCEDURES
' ============================================

Private Sub GenerateMountains()
    Dim i As Integer

    ' Set ground position (thin strip at bottom)
    GroundY = picGame.ScaleHeight - GROUND_HEIGHT

    ' Generate small terrain variations for ground
    For i = 1 To 50
        Mountains(i).X = (i - 1) * (picGame.ScaleWidth / 49)
        ' Small jagged variations in ground (just a few pixels)
        Mountains(i).Height = GroundY - 3 - Rnd * 6
    Next i

    ' Generate ground structures
    GenerateStructures
End Sub

Private Sub GenerateStructures()
    Dim i As Integer
    Dim spacing As Single

    spacing = picGame.ScaleWidth / 16

    For i = 1 To 15
        Structures(i).X = spacing * i + (Rnd - 0.5) * 30

        ' Random structure type
        Structures(i).StructureType = Int(Rnd * 5) + 1

        Select Case Structures(i).StructureType
            Case STRUCT_TOWER
                Structures(i).Height = 25 + Rnd * 20
                Structures(i).Width = 8
            Case STRUCT_DOME
                Structures(i).Height = 15 + Rnd * 10
                Structures(i).Width = 20 + Rnd * 10
            Case STRUCT_ANTENNA
                Structures(i).Height = 35 + Rnd * 25
                Structures(i).Width = 4
            Case STRUCT_BUILDING
                Structures(i).Height = 20 + Rnd * 15
                Structures(i).Width = 25 + Rnd * 15
            Case STRUCT_TREE
                Structures(i).Height = 15 + Rnd * 12
                Structures(i).Width = 12 + Rnd * 8
        End Select
    Next i
End Sub

Private Sub GenerateCave()
    ' Create cave opening for refueling
    CaveFloorY = picGame.ScaleHeight - 50
    CaveCeilingY = picGame.ScaleHeight - 120

    ' Position fuel icon in the cave
    FuelIcon.Active = True
    FuelIcon.X = picGame.ScaleWidth * 0.7
    FuelIcon.Y = (CaveCeilingY + CaveFloorY) / 2 - 15
    FuelIcon.Width = 40
    FuelIcon.Height = 30
End Sub

Private Sub DrawMountains()
    Dim i As Integer
    Dim SurfaceColor As Long
    Dim DarkColor As Long

    SurfaceColor = LevelColors((Level - 1) Mod 10 + 1)

    ' Create darker shade for depth
    Dim r As Integer, g As Integer, b As Integer
    r = (SurfaceColor And &HFF&) * 0.6
    g = ((SurfaceColor And &HFF00&) \ 256) * 0.6
    b = ((SurfaceColor And &HFF0000) \ 65536) * 0.6
    DarkColor = RGB(r, g, b)

    ' Draw thin ground strip at bottom
    picGame.Line (0, GroundY)-(picGame.ScaleWidth, picGame.ScaleHeight), SurfaceColor, BF

    ' Draw slight terrain variation on top of ground
    For i = 1 To 49
        picGame.Line (Mountains(i).X, Mountains(i).Height)-(Mountains(i + 1).X, Mountains(i + 1).Height), DarkColor
    Next i

    ' Draw ground structures
    DrawStructures SurfaceColor
End Sub

Private Sub DrawStructures(SurfaceColor As Long)
    Dim i As Integer
    Dim X As Single, Y As Single
    Dim w As Single, h As Single
    Dim StructColor As Long
    Dim HighlightColor As Long

    ' Structure colors
    StructColor = RGB(150, 120, 80)
    HighlightColor = RGB(200, 180, 140)

    For i = 1 To 15
        X = Structures(i).X
        Y = GroundY
        w = Structures(i).Width
        h = Structures(i).Height

        Select Case Structures(i).StructureType
            Case STRUCT_TOWER
                ' Tall thin tower with platform on top
                picGame.Line (X, Y)-(X + w, Y - h), StructColor, BF
                picGame.Line (X - 3, Y - h)-(X + w + 3, Y - h - 4), HighlightColor, BF
                ' Antenna on top
                picGame.Line (X + w / 2, Y - h - 4)-(X + w / 2, Y - h - 15), RGB(255, 255, 255)
                ' Blinking light
                If Int(Timer * 3) Mod 2 = 0 Then
                    picGame.Circle (X + w / 2, Y - h - 15), 2, RGB(255, 0, 0)
                End If

            Case STRUCT_DOME
                ' Dome/observatory building
                picGame.Line (X, Y)-(X + w, Y - h * 0.4), StructColor, BF
                picGame.Circle (X + w / 2, Y - h * 0.4), w / 2, HighlightColor
                ' Window
                picGame.Circle (X + w / 2, Y - h * 0.5), w / 4, RGB(100, 150, 200)

            Case STRUCT_ANTENNA
                ' Tall antenna/radio tower
                picGame.Line (X + w / 2, Y)-(X + w / 2, Y - h), RGB(200, 200, 200)
                ' Cross beams
                picGame.Line (X, Y - h * 0.3)-(X + w * 2, Y - h * 0.3), RGB(150, 150, 150)
                picGame.Line (X, Y - h * 0.6)-(X + w * 2, Y - h * 0.6), RGB(150, 150, 150)
                ' Dish at top
                picGame.Circle (X + w / 2, Y - h), 6, RGB(180, 180, 200)
                ' Blinking light
                If Int(Timer * 2) Mod 2 = 0 Then
                    picGame.Circle (X + w / 2, Y - h + 2), 2, RGB(255, 100, 100)
                End If

            Case STRUCT_BUILDING
                ' Rectangular building with windows
                picGame.Line (X, Y)-(X + w, Y - h), StructColor, BF
                ' Roof
                picGame.Line (X - 2, Y - h)-(X + w + 2, Y - h - 5), DarkenColor(StructColor), BF
                ' Windows
                Dim wx As Integer, wy As Integer
                For wx = 3 To w - 5 Step 8
                    For wy = 5 To h - 8 Step 10
                        If Rnd > 0.3 Then
                            picGame.Line (X + wx, Y - wy)-(X + wx + 4, Y - wy - 6), RGB(255, 255, 150), BF
                        Else
                            picGame.Line (X + wx, Y - wy)-(X + wx + 4, Y - wy - 6), RGB(50, 50, 80), BF
                        End If
                    Next wy
                Next wx

            Case STRUCT_TREE
                ' Alien tree/plant
                picGame.Line (X + w / 2, Y)-(X + w / 2, Y - h * 0.6), RGB(100, 80, 50)
                ' Foliage (triangular)
                Dim ty As Single
                ty = Y - h * 0.6
                picGame.Line (X, ty)-(X + w / 2, Y - h), RGB(50, 150, 50)
                picGame.Line (X + w, ty)-(X + w / 2, Y - h), RGB(50, 150, 50)
                picGame.Line (X, ty)-(X + w, ty), RGB(50, 150, 50)
                ' Second layer
                picGame.Line (X + 2, ty + 5)-(X + w / 2, ty - 8), RGB(80, 180, 80)
                picGame.Line (X + w - 2, ty + 5)-(X + w / 2, ty - 8), RGB(80, 180, 80)
        End Select
    Next i
End Sub

Private Function DarkenColor(c As Long) As Long
    Dim r As Integer, g As Integer, b As Integer
    r = (c And &HFF&) * 0.7
    g = ((c And &HFF00&) \ 256) * 0.7
    b = ((c And &HFF0000) \ 65536) * 0.7
    DarkenColor = RGB(r, g, b)
End Function

Private Sub DrawCave()
    Dim i As Integer
    Dim SurfaceColor As Long
    Dim CaveStartX As Single
    Dim CaveEndX As Single

    SurfaceColor = LevelColors((Level - 1) Mod 10 + 1)

    CaveStartX = CaveScrollX
    CaveEndX = CaveScrollX + CAVE_SECTION_WIDTH

    ' Clamp to screen bounds for drawing
    If CaveStartX < 0 Then CaveStartX = 0
    If CaveEndX > picGame.ScaleWidth Then CaveEndX = picGame.ScaleWidth

    ' Draw normal ground on the LEFT side of cave (before cave entrance)
    If CaveScrollX > 0 Then
        ' Ground strip before cave
        picGame.Line (0, GroundY)-(CaveScrollX, picGame.ScaleHeight), SurfaceColor, BF

        ' Draw structures only in the non-cave area
        DrawStructuresInRange 0, CaveScrollX
    End If

    ' Draw the CAVE SECTION (ceiling and floor)
    If CaveStartX < picGame.ScaleWidth And CaveEndX > 0 Then
        ' Cave ceiling
        Dim drawX As Single
        For drawX = CaveStartX To CaveEndX Step 10
            Dim CeilOffset As Single
            CeilOffset = Sin(drawX * 0.05) * 8
            picGame.Line (drawX, 0)-(drawX + 10, CaveCeilingY + CeilOffset), SurfaceColor, BF

            ' Stalactites
            If Int(drawX) Mod 50 < 10 Then
                Dim stalHeight As Single
                stalHeight = 12 + (Sin(drawX * 0.1) * 8)
                picGame.Line (drawX, CaveCeilingY + CeilOffset)-(drawX + 5, CaveCeilingY + CeilOffset + stalHeight), SurfaceColor
                picGame.Line (drawX + 10, CaveCeilingY + CeilOffset)-(drawX + 5, CaveCeilingY + CeilOffset + stalHeight), SurfaceColor
            End If
        Next drawX

        ' Cave floor
        For drawX = CaveStartX To CaveEndX Step 10
            Dim FloorOffset As Single
            FloorOffset = Sin(drawX * 0.07) * 6
            picGame.Line (drawX, CaveFloorY - FloorOffset)-(drawX + 10, picGame.ScaleHeight), SurfaceColor, BF

            ' Stalagmites
            If Int(drawX) Mod 70 < 10 Then
                Dim stagHeight As Single
                stagHeight = 10 + (Sin(drawX * 0.08) * 6)
                picGame.Line (drawX, CaveFloorY - FloorOffset)-(drawX + 4, CaveFloorY - FloorOffset - stagHeight), SurfaceColor
                picGame.Line (drawX + 8, CaveFloorY - FloorOffset)-(drawX + 4, CaveFloorY - FloorOffset - stagHeight), SurfaceColor
            End If
        Next drawX

        ' Cave entrance/exit markers (visible walls)
        If CaveScrollX > 0 And CaveScrollX < picGame.ScaleWidth Then
            ' Left wall of cave (entrance)
            picGame.Line (CaveScrollX, CaveCeilingY)-(CaveScrollX + 5, GroundY), SurfaceColor, BF
            picGame.Line (CaveScrollX, 0)-(CaveScrollX, CaveCeilingY), SurfaceColor
            picGame.Line (CaveScrollX, CaveFloorY)-(CaveScrollX, GroundY), SurfaceColor
        End If

        If CaveScrollX + CAVE_SECTION_WIDTH > 0 And CaveScrollX + CAVE_SECTION_WIDTH < picGame.ScaleWidth Then
            ' Right wall of cave (exit)
            picGame.Line (CaveScrollX + CAVE_SECTION_WIDTH - 5, CaveCeilingY)-(CaveScrollX + CAVE_SECTION_WIDTH, GroundY), SurfaceColor, BF
        End If
    End If

    ' Draw normal ground on the RIGHT side of cave (after cave exit)
    If CaveScrollX + CAVE_SECTION_WIDTH < picGame.ScaleWidth Then
        Dim rightStart As Single
        rightStart = CaveScrollX + CAVE_SECTION_WIDTH
        If rightStart < 0 Then rightStart = 0
        picGame.Line (rightStart, GroundY)-(picGame.ScaleWidth, picGame.ScaleHeight), SurfaceColor, BF

        ' Draw structures only in the non-cave area
        DrawStructuresInRange rightStart, picGame.ScaleWidth
    End If

    ' Draw FUEL icon if active and on screen
    If FuelIcon.Active Then
        If FuelIcon.X > -50 And FuelIcon.X < picGame.ScaleWidth + 50 Then
            DrawFuelIcon
        End If
    End If
End Sub

Private Sub DrawStructuresInRange(StartX As Single, EndX As Single)
    Dim i As Integer
    Dim X As Single, Y As Single
    Dim w As Single, h As Single
    Dim StructColor As Long
    Dim HighlightColor As Long
    Dim SurfaceColor As Long

    SurfaceColor = LevelColors((Level - 1) Mod 10 + 1)
    StructColor = RGB(150, 120, 80)
    HighlightColor = RGB(200, 180, 140)

    For i = 1 To 15
        X = Structures(i).X
        If X >= StartX - 50 And X <= EndX + 50 Then
            Y = GroundY
            w = Structures(i).Width
            h = Structures(i).Height

            Select Case Structures(i).StructureType
                Case STRUCT_TOWER
                    picGame.Line (X, Y)-(X + w, Y - h), StructColor, BF
                    picGame.Line (X - 3, Y - h)-(X + w + 3, Y - h - 4), HighlightColor, BF
                    picGame.Line (X + w / 2, Y - h - 4)-(X + w / 2, Y - h - 15), RGB(255, 255, 255)
                    If Int(Timer * 3) Mod 2 = 0 Then
                        picGame.Circle (X + w / 2, Y - h - 15), 2, RGB(255, 0, 0)
                    End If

                Case STRUCT_DOME
                    picGame.Line (X, Y)-(X + w, Y - h * 0.4), StructColor, BF
                    picGame.Circle (X + w / 2, Y - h * 0.4), w / 2, HighlightColor

                Case STRUCT_ANTENNA
                    picGame.Line (X + w / 2, Y)-(X + w / 2, Y - h), RGB(200, 200, 200)
                    picGame.Line (X, Y - h * 0.3)-(X + w * 2, Y - h * 0.3), RGB(150, 150, 150)
                    picGame.Line (X, Y - h * 0.6)-(X + w * 2, Y - h * 0.6), RGB(150, 150, 150)
                    picGame.Circle (X + w / 2, Y - h), 6, RGB(180, 180, 200)
                    If Int(Timer * 2) Mod 2 = 0 Then
                        picGame.Circle (X + w / 2, Y - h + 2), 2, RGB(255, 100, 100)
                    End If

                Case STRUCT_BUILDING
                    picGame.Line (X, Y)-(X + w, Y - h), StructColor, BF
                    picGame.Line (X - 2, Y - h)-(X + w + 2, Y - h - 5), DarkenColor(StructColor), BF

                Case STRUCT_TREE
                    picGame.Line (X + w / 2, Y)-(X + w / 2, Y - h * 0.6), RGB(100, 80, 50)
                    Dim ty As Single
                    ty = Y - h * 0.6
                    picGame.Line (X, ty)-(X + w / 2, Y - h), RGB(50, 150, 50)
                    picGame.Line (X + w, ty)-(X + w / 2, Y - h), RGB(50, 150, 50)
            End Select
        End If
    Next i
End Sub

Private Sub DrawFuelIcon()
    Dim X As Single, Y As Single

    X = FuelIcon.X
    Y = FuelIcon.Y

    ' Fuel canister shape
    picGame.Line (X, Y)-(X + 40, Y + 30), RGB(200, 50, 50), BF
    picGame.Line (X + 5, Y - 5)-(X + 35, Y), RGB(150, 40, 40), BF

    ' Highlight
    picGame.Line (X + 2, Y + 2)-(X + 38, Y + 8), RGB(255, 100, 100), BF

    ' FUEL text
    picGame.ForeColor = RGB(255, 255, 255)
    picGame.CurrentX = X + 5
    picGame.CurrentY = Y + 10
    picGame.Print "FUEL"

    ' Pulsing glow effect
    If Int(Timer * 4) Mod 2 = 0 Then
        picGame.Circle (X + 20, Y + 15), 25, RGB(255, 255, 0)
    End If
End Sub

Private Sub Form_Load()
    ' Initialize random seed
    Randomize Timer

    ' Enable sound by default
    SoundEnabled = True
    SoundPath = App.Path & "\sounds\"

    ' Set up level colors
    LevelColors(1) = RGB(180, 180, 0)    ' Dark yellow
    LevelColors(2) = RGB(0, 150, 0)      ' Dark green
    LevelColors(3) = RGB(180, 0, 0)      ' Dark red
    LevelColors(4) = RGB(0, 100, 180)    ' Blue
    LevelColors(5) = RGB(150, 0, 150)    ' Purple
    LevelColors(6) = RGB(0, 180, 180)    ' Cyan
    LevelColors(7) = RGB(180, 100, 0)    ' Orange
    LevelColors(8) = RGB(100, 100, 100)  ' Gray
    LevelColors(9) = RGB(200, 200, 200)  ' Light gray
    LevelColors(10) = RGB(255, 255, 255) ' White

    ' Initialize player
    PlayerWidth = 40
    PlayerHeight = 20
    PlayerSpeed = 4
    LiftSpeed = 2
    Level = 1  ' Initialize level for title screen display

    ' Initialize stars
    InitializeStars

    ' Initialize mountain terrain
    GenerateMountains

    ' High score file
    HighScoreFile = App.Path & "\highscore.dat"
    LoadHighScore

    ' Show title screen
    GameRunning = False
    GameOver = False
    ShowTitleScreen = True
    lblMessage.Visible = False  ' We'll draw our own title screen

    ' Start timer for title screen animation
    tmrGame.Enabled = True

    UpdateHUD
End Sub

Private Sub InitializeStars()
    Dim i As Integer
    For i = 1 To 100
        Stars(i).X = Rnd * picGame.ScaleWidth
        Stars(i).Y = Rnd * picGame.ScaleHeight
        Stars(i).Speed = 1 + Rnd * 3
        Stars(i).Brightness = 100 + Int(Rnd * 155)
    Next i
End Sub

Private Sub StartGame()
    ' Reset game state
    Score = 0
    Lives = 3
    Level = 1
    Fuel = MAX_FUEL
    LaserHeat = 0
    LaserOverheated = False
    CurrentWave = 1
    EnemiesInWave = 0
    EnemiesDestroyed = 0
    WaveComplete = False
    AsteroidBelt = False
    RefuelingMode = False
    RefuelTunnelsPassed = 0
    NextExtraLife = 5000

    ' Reset refuel thresholds
    RefuelAt75 = False
    RefuelAt50 = False
    RefuelAt20 = False

    ' Position player
    PlayerX = 80
    PlayerY = picGame.ScaleHeight / 2

    ' Regenerate terrain and structures
    GenerateMountains

    ' Clear arrays
    ClearAllEntities

    ' Start game
    GameRunning = True
    GameOver = False
    Paused = False
    lblMessage.Visible = False

    ' Play start sound
    PlayStartGameSound

    ' Start timers
    tmrGame.Enabled = True
    tmrSpawn.Enabled = True
    tmrEnemyFire.Enabled = True
    tmrRefuel.Enabled = True

    ' Spawn first wave
    SpawnWave

    UpdateHUD
End Sub

Private Sub ClearAllEntities()
    Dim i As Integer

    For i = 1 To 50
        Bullets(i).Active = False
    Next i

    For i = 1 To 30
        Enemies(i).Active = False
    Next i

    For i = 1 To 100
        Asteroids(i).Active = False
    Next i

    ' Clear explosions
    ClearExplosions

    ' Deactivate fuel icon
    FuelIcon.Active = False
End Sub

Private Sub SpawnWave()
    Dim i As Integer
    Dim EnemyType As Integer
    Dim NumEnemies As Integer

    WaveComplete = False
    EnemiesDestroyed = 0

    ' Determine enemy type based on wave (cycles through enemy types)
    EnemyType = ((CurrentWave - 1) Mod 6) + 1

    ' Number of enemies
    Select Case EnemyType
        Case ENEMY_SWOOPER, ENEMY_LTF
            NumEnemies = 5
        Case ENEMY_SAUCER
            NumEnemies = 6
        Case Else
            NumEnemies = 4
    End Select

    EnemiesInWave = NumEnemies

    ' Spawn enemies
    For i = 1 To NumEnemies
        SpawnEnemy EnemyType, i
    Next i

    ' Random killer satellite after level 4
    If Level >= 4 And Rnd < 0.3 Then
        SpawnEnemy ENEMY_SATELLITE, 1
    End If
End Sub

Private Sub SpawnEnemy(EnemyType As Integer, Index As Integer)
    Dim i As Integer
    Dim slot As Integer
    Dim PlayAreaHeight As Single
    Dim MinY As Single
    Dim MaxY As Single

    ' Calculate playable area (above ground and structures)
    MinY = 40
    MaxY = GroundY - 90  ' Stay well above ground structures
    PlayAreaHeight = MaxY - MinY

    ' Find empty slot
    slot = -1
    For i = 1 To 30
        If Not Enemies(i).Active Then
            slot = i
            Exit For
        End If
    Next i

    If slot = -1 Then Exit Sub

    With Enemies(slot)
        .Active = True
        .EnemyType = EnemyType
        .Visible = True
        .Health = GetEnemyHealth(Level)

        Select Case EnemyType
            Case ENEMY_SWOOPER
                .Width = 30
                .Height = 15
                .X = picGame.ScaleWidth + (Index * 50)
                .Y = MinY + Rnd * PlayAreaHeight
                .SpeedX = -3 - (Level * 0.3)
                .SpeedY = 0
                .CanFire = False

            Case ENEMY_URBITE
                .Width = 25
                .Height = 20
                .X = picGame.ScaleWidth + (Index * 60)
                .Y = MinY + Rnd * PlayAreaHeight
                .SpeedX = -2.5
                .SpeedY = (Rnd - 0.5) * 2
                .CanFire = True

            Case ENEMY_LTF
                .Width = 35
                .Height = 12
                .X = picGame.ScaleWidth + (Index * 40)
                .Y = PlayerY + (Rnd - 0.5) * 80
                If .Y < MinY Then .Y = MinY
                If .Y > MaxY Then .Y = MaxY
                .SpeedX = -4 - (Level * 0.2)
                .SpeedY = 0
                .CanFire = False

            Case ENEMY_DRAMITE
                .Width = 30
                .Height = 25
                .X = picGame.ScaleWidth + (Index * 70)
                .Y = MinY + Rnd * PlayAreaHeight
                .SpeedX = -2
                .SpeedY = (Rnd - 0.5) * 1.5
                .CanFire = True

            Case ENEMY_SAUCER
                .Width = 28
                .Height = 14
                If Rnd < 0.5 Then
                    .X = picGame.ScaleWidth + 50
                    .SpeedX = -3
                Else
                    .X = -50
                    .SpeedX = 3
                End If
                .Y = MinY + (Index * 40)
                If .Y > MaxY Then .Y = MaxY
                .SpeedY = (Rnd - 0.5) * 2
                .CanFire = False

            Case ENEMY_BYNITE
                .Width = 25
                .Height = 22
                .X = picGame.ScaleWidth + (Index * 60)
                .Y = MinY + Rnd * PlayAreaHeight
                .SpeedX = -2.5
                .SpeedY = (Rnd - 0.5) * 1.5
                .CanFire = True

            Case ENEMY_SATELLITE
                .Width = 20
                .Height = 20
                .X = picGame.ScaleWidth
                .Y = MinY + Rnd * PlayAreaHeight
                .SpeedX = -1.5
                .SpeedY = (Rnd - 0.5) * 3
                .CanFire = False
                .Health = 1
        End Select
    End With
End Sub

Private Function GetEnemyHealth(GameLevel As Integer) As Integer
    If GameLevel = 1 Then
        GetEnemyHealth = 1
    ElseIf GameLevel = 2 Then
        GetEnemyHealth = 2
    Else
        GetEnemyHealth = 3
    End If
End Function

Private Sub SpawnAsteroidBelt()
    Dim i As Integer
    Dim NumAsteroids As Integer

    AsteroidBelt = True
    NumAsteroids = 30 + (Level * 10)
    If NumAsteroids > 100 Then NumAsteroids = 100

    For i = 1 To NumAsteroids
        Asteroids(i).Active = True
        Asteroids(i).X = picGame.ScaleWidth + (Rnd * 500) + (i * 20)
        Asteroids(i).Y = Rnd * picGame.ScaleHeight
        Asteroids(i).SpeedX = -4 - (Rnd * 3)
        Asteroids(i).Size = 8 + Int(Rnd * 15)
    Next i
End Sub

Private Sub StartRefueling()
    RefuelingMode = True
    CaveEntering = True
    CaveExiting = False

    ' Cave starts off-screen to the right and scrolls in
    CaveScrollX = picGame.ScaleWidth + 50
    CaveWidth = CAVE_SECTION_WIDTH

    ' Set cave ceiling and floor (make narrower each time)
    Dim CaveReduction As Single
    CaveReduction = RefuelTunnelsPassed * 10

    ' Cave takes up middle portion of screen height
    CaveCeilingY = 80 + CaveReduction
    CaveFloorY = GroundY - 20 - CaveReduction

    ' Minimum cave height
    If CaveFloorY - CaveCeilingY < 80 Then
        CaveFloorY = CaveCeilingY + 80
    End If

    ' Position fuel icon in the middle of the cave section
    FuelIcon.Active = True
    FuelIcon.X = CaveScrollX + CAVE_SECTION_WIDTH / 2
    FuelIcon.Y = (CaveCeilingY + CaveFloorY) / 2 - 15
    FuelIcon.Width = 40
    FuelIcon.Height = 30

    ' Clear enemies and bullets
    Dim i As Integer
    For i = 1 To 30
        Enemies(i).Active = False
    Next i
    For i = 1 To 50
        Bullets(i).Active = False
    Next i

    ' Play a sound to indicate refuel sequence starting
    PlayRefuelSound
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    ' Handle title screen
    If ShowTitleScreen And KeyCode = vbKeySpace Then
        ShowTitleScreen = False
        StartGame
        Exit Sub
    End If

    ' Handle game over
    If GameOver And KeyCode = vbKeySpace Then
        GameOver = False
        StartGame
        Exit Sub
    End If

    If Not GameRunning Then Exit Sub

    Select Case KeyCode
        Case vbKeyUp
            MoveUp = True
        Case vbKeyDown
            MoveDown = True
        Case vbKeyLeft
            MoveLeft = True
        Case vbKeyRight
            MoveRight = True
        Case vbKeyControl
            Firing = True
        Case vbKey1
            LiftSpeed = 1
        Case vbKey2
            LiftSpeed = 2
        Case vbKey3
            LiftSpeed = 3
        Case vbKeyS
            ' Toggle sound
            SoundEnabled = Not SoundEnabled
            If SoundEnabled Then
                Beep 800, 50
            End If
        Case vbKeyP
            ' Toggle pause
            Paused = Not Paused
            If Paused Then
                Beep 500, 50
            Else
                Beep 800, 50
            End If
    End Select
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
    Select Case KeyCode
        Case vbKeyUp
            MoveUp = False
        Case vbKeyDown
            MoveDown = False
        Case vbKeyLeft
            MoveLeft = False
        Case vbKeyRight
            MoveRight = False
        Case vbKeyControl
            Firing = False
    End Select
End Sub

Private Sub tmrGame_Timer()
    ' Handle title screen
    If ShowTitleScreen Then
        DrawTitleScreen
        Exit Sub
    End If

    ' Handle game over screen
    If GameOver Then
        UpdateExplosions  ' Keep explosions animating
        DrawGameOverScreen
        Exit Sub
    End If

    If Not GameRunning Then Exit Sub

    ' Handle pause
    If Paused Then
        DrawPauseScreen
        Exit Sub
    End If

    ' Update game logic
    UpdatePlayer
    UpdateBullets
    UpdateEnemies
    UpdateAsteroids
    UpdateExplosions
    UpdateStructures
    UpdateCaveScroll
    UpdateLaserHeat
    UpdateFuel
    CheckCollisions
    CheckFuelPickup
    CheckCaveCollision
    CheckWaveComplete
    CheckExtraLife

    ' Render
    RenderGame
    UpdateHUD
End Sub

Private Sub UpdatePlayer()
    Dim MoveSpeed As Single
    Dim MaxPlayerY As Single

    MoveSpeed = PlayerSpeed * (LiftSpeed * 0.5 + 0.5)

    If MoveUp Then PlayerY = PlayerY - MoveSpeed
    If MoveDown Then PlayerY = PlayerY + MoveSpeed
    If MoveLeft Then PlayerX = PlayerX - MoveSpeed * 0.7
    If MoveRight Then PlayerX = PlayerX + MoveSpeed * 0.7

    ' Calculate max Y based on mode
    If RefuelingMode Then
        MaxPlayerY = CaveFloorY - PlayerHeight - 5
    Else
        MaxPlayerY = GroundY - PlayerHeight - 60  ' Stay above structures
    End If

    ' Bounds checking
    If PlayerX < 10 Then PlayerX = 10
    If PlayerX > picGame.ScaleWidth - PlayerWidth - 10 Then PlayerX = picGame.ScaleWidth - PlayerWidth - 10
    If PlayerY < 30 Then PlayerY = 30
    If PlayerY > MaxPlayerY Then PlayerY = MaxPlayerY

    ' Fire laser
    If Firing And Not LaserOverheated Then
        FireLaser
    End If
End Sub

Private Sub FireLaser()
    Dim i As Integer
    Static LastShot As Single

    ' Rate limiting
    If Timer - LastShot < 0.1 Then Exit Sub
    LastShot = Timer

    ' Find empty bullet slot
    For i = 1 To 50
        If Not Bullets(i).Active Then
            Bullets(i).Active = True
            Bullets(i).X = PlayerX + PlayerWidth
            Bullets(i).Y = PlayerY + PlayerHeight / 2
            Bullets(i).SpeedX = 12
            Bullets(i).IsEnemy = False

            ' Play laser sound
            PlayLaserSound

            ' Add heat
            LaserHeat = LaserHeat + HEAT_PER_SHOT
            If LaserHeat >= MAX_HEAT Then
                LaserOverheated = True
                PlayOverheatWarningSound
                ' Overheated - player explodes!
                PlayerDeath
            End If
            Exit For
        End If
    Next i
End Sub

Private Sub UpdateBullets()
    Dim i As Integer

    For i = 1 To 50
        If Bullets(i).Active Then
            Bullets(i).X = Bullets(i).X + Bullets(i).SpeedX

            ' Remove if off screen
            If Bullets(i).X < 0 Or Bullets(i).X > picGame.ScaleWidth Then
                Bullets(i).Active = False
            End If
        End If
    Next i
End Sub

Private Sub UpdateEnemies()
    Dim i As Integer
    Dim MinY As Single
    Dim MaxY As Single

    MinY = 30  ' Top boundary
    MaxY = GroundY - 70  ' Stay above ground and structures

    For i = 1 To 30
        If Enemies(i).Active Then
            With Enemies(i)
                .X = .X + .SpeedX
                .Y = .Y + .SpeedY

                ' Bounce off top/bottom - keep above ground!
                If .Y < MinY Then
                    .Y = MinY
                    .SpeedY = Abs(.SpeedY)
                End If
                If .Y > MaxY - .Height Then
                    .Y = MaxY - .Height
                    .SpeedY = -Abs(.SpeedY)
                End If

                ' Bynites become invisible after first hit in level 2+
                If .EnemyType = ENEMY_BYNITE And Level >= 2 Then
                    If .Health < GetEnemyHealth(Level) Then
                        .Visible = (Int(Timer * 10) Mod 3 = 0) ' Flicker
                    End If
                End If

                ' Remove if off screen (left side)
                If .X < -.Width - 50 Then
                    .Active = False
                End If

                ' Saucers wrap around
                If .EnemyType = ENEMY_SAUCER Then
                    If .X > picGame.ScaleWidth + 50 Then .X = -50
                    If .X < -50 And .SpeedX < 0 Then .X = picGame.ScaleWidth + 50
                End If
            End With
        End If
    Next i
End Sub

Private Sub UpdateStructures()
    Dim i As Integer

    ' Don't scroll structures during refueling (cave takes over)
    If RefuelingMode Then Exit Sub

    ' Scroll all structures left
    For i = 1 To 15
        Structures(i).X = Structures(i).X - SCROLL_SPEED

        ' If structure goes off left side, regenerate it on the right
        If Structures(i).X < -Structures(i).Width - 50 Then
            RegenerateStructure i
        End If
    Next i

    ' Also scroll mountain terrain points
    For i = 1 To 50
        Mountains(i).X = Mountains(i).X - SCROLL_SPEED
        If Mountains(i).X < -20 Then
            Mountains(i).X = picGame.ScaleWidth + 20
            Mountains(i).Height = GroundY - 3 - Rnd * 6
        End If
    Next i
End Sub

Private Sub RegenerateStructure(Index As Integer)
    ' Place structure on the right side of screen
    Structures(Index).X = picGame.ScaleWidth + 50 + Rnd * 100

    ' Random structure type
    Structures(Index).StructureType = Int(Rnd * 5) + 1

    Select Case Structures(Index).StructureType
        Case STRUCT_TOWER
            Structures(Index).Height = 25 + Rnd * 20
            Structures(Index).Width = 8
        Case STRUCT_DOME
            Structures(Index).Height = 15 + Rnd * 10
            Structures(Index).Width = 20 + Rnd * 10
        Case STRUCT_ANTENNA
            Structures(Index).Height = 35 + Rnd * 25
            Structures(Index).Width = 4
        Case STRUCT_BUILDING
            Structures(Index).Height = 20 + Rnd * 15
            Structures(Index).Width = 25 + Rnd * 15
        Case STRUCT_TREE
            Structures(Index).Height = 15 + Rnd * 12
            Structures(Index).Width = 12 + Rnd * 8
    End Select
End Sub

Private Sub UpdateCaveScroll()
    If Not RefuelingMode Then Exit Sub

    ' Scroll the cave section left
    CaveScrollX = CaveScrollX - SCROLL_SPEED

    ' Also scroll the fuel icon with the cave
    If FuelIcon.Active Then
        FuelIcon.X = FuelIcon.X - SCROLL_SPEED
    End If

    ' Check if the entire cave has scrolled off the left side
    If CaveScrollX + CAVE_SECTION_WIDTH < -50 Then
        ' Cave is completely gone
        RefuelingMode = False
        FuelIcon.Active = False

        ' If player survived without getting fuel, continue game
        PlayerY = GroundY / 2 - PlayerHeight
        SpawnWave
        PlayWaveCompleteSound
    End If
End Sub

Private Sub UpdateAsteroids()
    Dim i As Integer
    Dim AllGone As Boolean

    If Not AsteroidBelt Then Exit Sub

    AllGone = True

    For i = 1 To 100
        If Asteroids(i).Active Then
            Asteroids(i).X = Asteroids(i).X + Asteroids(i).SpeedX

            If Asteroids(i).X < -30 Then
                Asteroids(i).Active = False
            Else
                AllGone = False
            End If
        End If
    Next i

    ' Asteroid belt complete
    If AllGone And AsteroidBelt Then
        AsteroidBelt = False
        ' Award points
        Dim BeltBonus As Long
        BeltBonus = 1000 + ((Level - 1) * 500)
        If BeltBonus > 10000 Then BeltBonus = 10000
        Score = Score + BeltBonus

        ' Next wave
        CurrentWave = CurrentWave + 1
        If CurrentWave > 6 Then
            CurrentWave = 1
            Level = Level + 1
            PlayLevelUpSound
        End If
        SpawnWave
    End If
End Sub

Private Sub UpdateLaserHeat()
    ' Cool down laser
    If LaserHeat > 0 Then
        LaserHeat = LaserHeat - COOL_RATE
        If LaserHeat < 0 Then LaserHeat = 0
    End If

    ' Reset overheat when cooled
    If LaserOverheated And LaserHeat < 20 Then
        LaserOverheated = False
    End If
End Sub

Private Sub UpdateFuel()
    ' Don't consume fuel during refueling
    If RefuelingMode Then Exit Sub

    ' Consume fuel based on lift speed
    Fuel = Fuel - (0.01 * LiftSpeed)

    If Fuel <= 0 Then
        Fuel = 0
    End If

    ' Check refuel thresholds - trigger cave at 75%, 50%, 20%
    If Fuel <= 75 And Not RefuelAt75 Then
        RefuelAt75 = True
        StartRefueling
    ElseIf Fuel <= 50 And Not RefuelAt50 Then
        RefuelAt50 = True
        StartRefueling
    ElseIf Fuel <= 20 And Not RefuelAt20 Then
        RefuelAt20 = True
        StartRefueling
    End If
End Sub

Private Sub CheckCollisions()
    Dim i As Integer, j As Integer

    ' Check player bullets vs enemies
    For i = 1 To 50
        If Bullets(i).Active And Not Bullets(i).IsEnemy Then
            For j = 1 To 30
                If Enemies(j).Active Then
                    If BulletHitsEnemy(i, j) Then
                        Bullets(i).Active = False
                        Enemies(j).Health = Enemies(j).Health - 1

                        If Enemies(j).Health <= 0 Then
                            ' Enemy destroyed - create explosion!
                            CreateExplosion Enemies(j).X + Enemies(j).Width / 2, Enemies(j).Y + Enemies(j).Height / 2, Enemies(j).Width, RGB(255, 100, 0)
                            Score = Score + GetEnemyPoints(Enemies(j).EnemyType, Level)
                            Enemies(j).Active = False
                            EnemiesDestroyed = EnemiesDestroyed + 1
                            PlayEnemyDestroyedSound
                        Else
                            ' Enemy hit but not destroyed - small spark
                            CreateExplosion Bullets(i).X, Bullets(i).Y, 5, RGB(255, 255, 0)
                            PlayEnemyHitSound
                        End If
                        Exit For
                    End If
                End If
            Next j
        End If
    Next i

    ' Check player bullets vs asteroids
    For i = 1 To 50
        If Bullets(i).Active And Not Bullets(i).IsEnemy Then
            For j = 1 To 100
                If Asteroids(j).Active Then
                    If BulletHitsAsteroid(i, j) Then
                        Bullets(i).Active = False
                        ' Create asteroid explosion
                        CreateExplosion Asteroids(j).X + Asteroids(j).Size / 2, Asteroids(j).Y + Asteroids(j).Size / 2, Asteroids(j).Size, RGB(150, 100, 50)
                        Asteroids(j).Active = False
                        Score = Score + 100
                        PlayAsteroidDestroyedSound
                        Exit For
                    End If
                End If
            Next j
        End If
    Next i

    ' Check enemy bullets vs player
    For i = 1 To 50
        If Bullets(i).Active And Bullets(i).IsEnemy Then
            If BulletHitsPlayer(i) Then
                Bullets(i).Active = False
                PlayerDeath
                Exit For
            End If
        End If
    Next i

    ' Check enemy collision with player
    For i = 1 To 30
        If Enemies(i).Active Then
            If EnemyHitsPlayer(i) Then
                PlayerDeath
                Exit For
            End If
        End If
    Next i

    ' Check asteroid collision with player
    If AsteroidBelt Then
        For i = 1 To 100
            If Asteroids(i).Active Then
                If AsteroidHitsPlayer(i) Then
                    PlayerDeath
                    Exit For
                End If
            End If
        Next i
    End If

End Sub

Private Sub CheckFuelPickup()
    If Not RefuelingMode Then Exit Sub
    If Not FuelIcon.Active Then Exit Sub

    ' Check if player collides with fuel icon
    If PlayerX + PlayerWidth >= FuelIcon.X And PlayerX <= FuelIcon.X + FuelIcon.Width Then
        If PlayerY + PlayerHeight >= FuelIcon.Y And PlayerY <= FuelIcon.Y + FuelIcon.Height Then
            ' Collected fuel!
            FuelIcon.Active = False
            Fuel = MAX_FUEL
            RefuelingMode = False
            RefuelTunnelsPassed = RefuelTunnelsPassed + 1

            ' Award refuel bonus
            Score = Score + (RefuelTunnelsPassed * 1000)

            ' Create celebratory explosion effect
            CreateExplosion FuelIcon.X + 20, FuelIcon.Y + 15, 20, RGB(0, 255, 0)

            ' Reset player position for normal gameplay
            PlayerX = 80
            PlayerY = GroundY / 2

            ' Spawn new wave of enemies
            SpawnWave

            PlayFuelCollectSound
            PlayRefuelCompleteSound
        End If
    End If
End Sub

Private Sub CheckCaveCollision()
    If Not RefuelingMode Then Exit Sub

    ' Only check collision if player is actually inside the cave section
    Dim PlayerCenterX As Single
    PlayerCenterX = PlayerX + PlayerWidth / 2

    ' Is player inside the cave area?
    If PlayerCenterX >= CaveScrollX And PlayerCenterX <= CaveScrollX + CAVE_SECTION_WIDTH Then
        ' Player is inside the cave - check ceiling/floor collision

        ' Check collision with cave ceiling
        If PlayerY < CaveCeilingY + 20 Then
            ' Hit ceiling
            CreateExplosion PlayerX + PlayerWidth / 2, PlayerY, 15, RGB(255, 100, 0)
            PlayerDeath
            Exit Sub
        End If

        ' Check collision with cave floor
        If PlayerY + PlayerHeight > CaveFloorY - 15 Then
            ' Hit floor
            CreateExplosion PlayerX + PlayerWidth / 2, PlayerY + PlayerHeight, 15, RGB(255, 100, 0)
            PlayerDeath
            Exit Sub
        End If
    Else
        ' Player is outside the cave - check if they hit the cave walls
        ' (trying to fly through solid ground where cave entrance/exit is)

        ' Check if player is at cave entrance wall
        If PlayerCenterX < CaveScrollX And PlayerX + PlayerWidth > CaveScrollX - 10 Then
            ' Near cave entrance - check if they're at cave opening height
            If PlayerY < CaveCeilingY Or PlayerY + PlayerHeight > CaveFloorY Then
                ' Trying to enter cave at wrong height - hit wall
                CreateExplosion PlayerX + PlayerWidth, PlayerY + PlayerHeight / 2, 10, RGB(255, 100, 0)
                PlayerDeath
                Exit Sub
            End If
        End If
    End If
End Sub

Private Function BulletHitsEnemy(BulletIdx As Integer, EnemyIdx As Integer) As Boolean
    With Enemies(EnemyIdx)
        If Bullets(BulletIdx).X >= .X And Bullets(BulletIdx).X <= .X + .Width Then
            If Bullets(BulletIdx).Y >= .Y And Bullets(BulletIdx).Y <= .Y + .Height Then
                BulletHitsEnemy = True
                Exit Function
            End If
        End If
    End With
    BulletHitsEnemy = False
End Function

Private Function BulletHitsAsteroid(BulletIdx As Integer, AstIdx As Integer) As Boolean
    With Asteroids(AstIdx)
        If Bullets(BulletIdx).X >= .X And Bullets(BulletIdx).X <= .X + .Size Then
            If Bullets(BulletIdx).Y >= .Y And Bullets(BulletIdx).Y <= .Y + .Size Then
                BulletHitsAsteroid = True
                Exit Function
            End If
        End If
    End With
    BulletHitsAsteroid = False
End Function

Private Function BulletHitsPlayer(BulletIdx As Integer) As Boolean
    If Bullets(BulletIdx).X >= PlayerX And Bullets(BulletIdx).X <= PlayerX + PlayerWidth Then
        If Bullets(BulletIdx).Y >= PlayerY And Bullets(BulletIdx).Y <= PlayerY + PlayerHeight Then
            BulletHitsPlayer = True
            Exit Function
        End If
    End If
    BulletHitsPlayer = False
End Function

Private Function EnemyHitsPlayer(EnemyIdx As Integer) As Boolean
    With Enemies(EnemyIdx)
        If .X < PlayerX + PlayerWidth And .X + .Width > PlayerX Then
            If .Y < PlayerY + PlayerHeight And .Y + .Height > PlayerY Then
                EnemyHitsPlayer = True
                Exit Function
            End If
        End If
    End With
    EnemyHitsPlayer = False
End Function

Private Function AsteroidHitsPlayer(AstIdx As Integer) As Boolean
    With Asteroids(AstIdx)
        If .X < PlayerX + PlayerWidth And .X + .Size > PlayerX Then
            If .Y < PlayerY + PlayerHeight And .Y + .Size > PlayerY Then
                AsteroidHitsPlayer = True
                Exit Function
            End If
        End If
    End With
    AsteroidHitsPlayer = False
End Function

Private Function GetEnemyPoints(EnemyType As Integer, GameLevel As Integer) As Long
    Dim BasePoints As Long

    Select Case EnemyType
        Case ENEMY_SWOOPER, ENEMY_URBITE
            BasePoints = 100
        Case ENEMY_LTF, ENEMY_DRAMITE
            BasePoints = 200
        Case ENEMY_SAUCER, ENEMY_BYNITE
            BasePoints = 300
        Case ENEMY_SATELLITE
            GetEnemyPoints = 400
            Exit Function
    End Select

    ' Points increase with level
    GetEnemyPoints = BasePoints + ((GameLevel - 1) * 100)
End Function

Private Sub PlayerDeath()
    Lives = Lives - 1

    ' Create player explosion
    CreateExplosion PlayerX + PlayerWidth / 2, PlayerY + PlayerHeight / 2, 30, RGB(255, 200, 0)

    ' Play death sound
    PlayPlayerDeathSound

    If Lives <= 0 Then
        ' Game Over
        GameRunning = False
        GameOver = True
        tmrSpawn.Enabled = False
        tmrEnemyFire.Enabled = False
        tmrRefuel.Enabled = False
        ' Keep tmrGame running for game over animation
        tmrGame.Enabled = True

        ' Play game over sound
        PlayGameOverSound

        ' Check high score
        If Score > HighScore Then
            HighScore = Score
            SaveHighScore
        End If

        ' Hide old label - we'll draw our own game over screen
        lblMessage.Visible = False
    Else
        ' Respawn
        PlayerX = 80
        PlayerY = picGame.ScaleHeight / 2
        LaserHeat = 0
        LaserOverheated = False
        Fuel = MAX_FUEL
        RefuelingMode = False

        ' Clear bullets
        Dim i As Integer
        For i = 1 To 50
            Bullets(i).Active = False
        Next i
    End If
End Sub

Private Sub CheckWaveComplete()
    If WaveComplete Then Exit Sub
    If AsteroidBelt Then Exit Sub
    If RefuelingMode Then Exit Sub

    ' Check if all enemies destroyed
    If EnemiesDestroyed >= EnemiesInWave Then
        WaveComplete = True

        ' Play wave complete sound
        PlayWaveCompleteSound

        ' Start asteroid belt between waves
        SpawnAsteroidBelt
    End If
End Sub

Private Sub CheckExtraLife()
    If Score >= NextExtraLife Then
        Lives = Lives + 1
        If Lives > 5 Then Lives = 5
        NextExtraLife = NextExtraLife + 10000
        PlayExtraLifeSound
    End If
End Sub

Private Sub tmrSpawn_Timer()
    ' Used for respawning enemies if wave gets stuck
    If Not GameRunning Then Exit Sub
    If AsteroidBelt Then Exit Sub
    If RefuelingMode Then Exit Sub

    ' Count active enemies
    Dim ActiveCount As Integer
    Dim i As Integer

    For i = 1 To 30
        If Enemies(i).Active Then ActiveCount = ActiveCount + 1
    Next i

    ' If no enemies and wave not complete, spawn new wave
    If ActiveCount = 0 And Not WaveComplete Then
        SpawnWave
    End If
End Sub

Private Sub tmrEnemyFire_Timer()
    If Not GameRunning Then Exit Sub

    Dim i As Integer, j As Integer

    For i = 1 To 30
        If Enemies(i).Active And Enemies(i).CanFire Then
            ' Only fire if on screen and facing player
            If Enemies(i).X < picGame.ScaleWidth - 50 And Enemies(i).X > PlayerX Then
                ' Find bullet slot
                For j = 1 To 50
                    If Not Bullets(j).Active Then
                        Bullets(j).Active = True
                        Bullets(j).X = Enemies(i).X
                        Bullets(j).Y = Enemies(i).Y + Enemies(i).Height / 2
                        Bullets(j).SpeedX = -8
                        Bullets(j).IsEnemy = True
                        PlayEnemyFireSound
                        Exit For
                    End If
                Next j
            End If
        End If
    Next i
End Sub

Private Sub tmrRefuel_Timer()
    If Not RefuelingMode Then Exit Sub

    ' In cave mode - just play occasional warning beeps
    ' Refueling happens when player collects the FUEL icon
    Static RefuelSoundCounter As Integer
    RefuelSoundCounter = RefuelSoundCounter + 1

    ' Play warning sound periodically
    If RefuelSoundCounter Mod 20 = 0 Then
        PlayRefuelSound
    End If

    ' Scroll the fuel icon slowly towards player
    If FuelIcon.Active Then
        FuelIcon.X = FuelIcon.X - 0.5
        If FuelIcon.X < -50 Then
            ' Fuel icon went off screen - reset it on right side
            FuelIcon.X = picGame.ScaleWidth + 50
        End If
    End If
End Sub

Private Sub RenderGame()
    Dim i As Integer

    ' Clear screen
    picGame.Cls

    ' Draw stars first (background)
    For i = 1 To 100
        Stars(i).X = Stars(i).X - Stars(i).Speed
        If Stars(i).X < 0 Then
            Stars(i).X = picGame.ScaleWidth
            Stars(i).Y = Rnd * picGame.ScaleHeight
        End If
        picGame.PSet (Stars(i).X, Stars(i).Y), RGB(Stars(i).Brightness, Stars(i).Brightness, Stars(i).Brightness)
    Next i

    ' Draw terrain based on mode
    If RefuelingMode Then
        ' Draw cave for refueling
        DrawCave
    Else
        ' Draw normal mountain terrain
        DrawMountains
    End If

    ' Draw player ship
    DrawPlayer

    ' Draw bullets
    For i = 1 To 50
        If Bullets(i).Active Then
            If Bullets(i).IsEnemy Then
                ' Enemy bullet - red
                picGame.Line (Bullets(i).X, Bullets(i).Y - 2)-(Bullets(i).X + 10, Bullets(i).Y + 2), RGB(255, 50, 50), BF
            Else
                ' Player laser - cyan
                picGame.Line (Bullets(i).X, Bullets(i).Y - 1)-(Bullets(i).X + 20, Bullets(i).Y + 1), RGB(0, 255, 255), BF
            End If
        End If
    Next i

    ' Draw enemies
    For i = 1 To 30
        If Enemies(i).Active And Enemies(i).Visible Then
            DrawEnemy i
        End If
    Next i

    ' Draw asteroids
    If AsteroidBelt Then
        For i = 1 To 100
            If Asteroids(i).Active Then
                picGame.Circle (Asteroids(i).X + Asteroids(i).Size / 2, Asteroids(i).Y + Asteroids(i).Size / 2), Asteroids(i).Size / 2, RGB(150, 100, 50)
                picGame.Circle (Asteroids(i).X + Asteroids(i).Size / 2, Asteroids(i).Y + Asteroids(i).Size / 2), Asteroids(i).Size / 3, RGB(100, 70, 30)
            End If
        Next i
    End If

    ' Draw explosions on top of everything
    DrawExplosions

    picGame.Refresh
End Sub

Private Sub DrawPlayer()
    ' Draw ship body (triangle-ish shape)
    Dim X As Single, Y As Single
    X = PlayerX
    Y = PlayerY

    ' Main body
    picGame.Line (X, Y + 5)-(X + 35, Y + 10), RGB(100, 100, 200), BF
    picGame.Line (X + 5, Y + 3)-(X + 30, Y + 17), RGB(80, 80, 180), BF

    ' Cockpit
    picGame.Line (X + 25, Y + 7)-(X + 35, Y + 13), RGB(150, 200, 255), BF

    ' Engine
    picGame.Line (X, Y + 7)-(X + 8, Y + 13), RGB(255, 150, 0), BF

    ' Nose
    picGame.Line (X + 35, Y + 8)-(X + 40, Y + 10), RGB(200, 200, 200)
    picGame.Line (X + 35, Y + 12)-(X + 40, Y + 10), RGB(200, 200, 200)

    ' Wing fins
    picGame.Line (X + 10, Y)-(X + 20, Y + 5), RGB(100, 100, 180)
    picGame.Line (X + 10, Y + 20)-(X + 20, Y + 15), RGB(100, 100, 180)
End Sub

Private Sub DrawEnemy(Index As Integer)
    Dim X As Single, Y As Single
    Dim W As Integer, H As Integer
    Dim c As Long

    With Enemies(Index)
        X = .X
        Y = .Y
        W = .Width
        H = .Height

        Select Case .EnemyType
            Case ENEMY_SWOOPER
                ' Green swooping ship
                c = RGB(0, 200, 0)
                picGame.Line (X, Y + H / 2)-(X + W, Y), c
                picGame.Line (X, Y + H / 2)-(X + W, Y + H), c
                picGame.Line (X + W, Y)-(X + W, Y + H), c
                picGame.Circle (X + W / 2, Y + H / 2), 5, c

            Case ENEMY_URBITE
                ' Red armed fighter
                c = RGB(255, 50, 50)
                picGame.Line (X, Y)-(X + W, Y + H / 2), c, BF
                picGame.Line (X, Y + H)-(X + W, Y + H / 2), c
                picGame.Circle (X + 5, Y + H / 2), 3, RGB(255, 255, 0)

            Case ENEMY_LTF
                ' Light triangular fighter - yellow
                c = RGB(255, 255, 0)
                picGame.Line (X, Y + H / 2)-(X + W, Y), c
                picGame.Line (X, Y + H / 2)-(X + W, Y + H), c
                picGame.Line (X + W, Y)-(X + W, Y + H), c

            Case ENEMY_DRAMITE
                ' Purple cruiser
                c = RGB(200, 50, 200)
                picGame.Line (X, Y + 2)-(X + W, Y + H - 2), c, BF
                picGame.Line (X, Y)-(X + 10, Y + H), c, BF
                picGame.Circle (X + 5, Y + H / 2), 4, RGB(255, 100, 100)

            Case ENEMY_SAUCER
                ' Classic saucer shape - silver
                c = RGB(180, 180, 200)
                picGame.Circle (X + W / 2, Y + H / 2), W / 2, c
                picGame.Line (X, Y + H / 2)-(X + W, Y + H / 2), c
                picGame.Circle (X + W / 2, Y + H / 2), W / 4, RGB(100, 100, 150)

            Case ENEMY_BYNITE
                ' Blue armed fighter
                c = RGB(50, 100, 255)
                picGame.Line (X, Y)-(X + W, Y + H), c, BF
                picGame.Line (X + W / 2, Y - 3)-(X + W / 2, Y + H + 3), RGB(255, 255, 255)
                picGame.Circle (X + 5, Y + H / 2), 3, RGB(255, 50, 50)

            Case ENEMY_SATELLITE
                ' Killer satellite - orange
                c = RGB(255, 150, 0)
                picGame.Circle (X + W / 2, Y + H / 2), W / 2, c
                picGame.Line (X + W / 2, Y)-(X + W / 2, Y + H), c
                picGame.Line (X, Y + H / 2)-(X + W, Y + H / 2), c
        End Select
    End With
End Sub

Private Sub DrawPauseScreen()
    Dim CenterX As Single
    Dim CenterY As Single
    Dim i As Integer

    CenterX = picGame.ScaleWidth / 2
    CenterY = picGame.ScaleHeight / 2

    ' Draw the current game state (frozen)
    picGame.Cls

    ' Draw stars (frozen)
    For i = 1 To 100
        picGame.PSet (Stars(i).X, Stars(i).Y), RGB(Stars(i).Brightness * 0.5, Stars(i).Brightness * 0.5, Stars(i).Brightness * 0.5)
    Next i

    ' Draw terrain (dimmed)
    If RefuelingMode Then
        DrawCave
    Else
        DrawMountains
    End If

    ' Draw player
    DrawPlayer

    ' Draw enemies (frozen)
    For i = 1 To 30
        If Enemies(i).Active And Enemies(i).Visible Then
            DrawEnemy i
        End If
    Next i

    ' Dark overlay
    picGame.Line (0, 0)-(picGame.ScaleWidth, picGame.ScaleHeight), RGB(0, 0, 0), BF
    picGame.FillStyle = 1  ' Transparent

    ' Re-draw some elements so they show through
    For i = 1 To 100
        picGame.PSet (Stars(i).X, Stars(i).Y), RGB(Stars(i).Brightness * 0.3, Stars(i).Brightness * 0.3, Stars(i).Brightness * 0.3)
    Next i

    ' Pause panel
    picGame.Line (CenterX - 120, CenterY - 60)-(CenterX + 120, CenterY + 60), RGB(20, 20, 60), BF
    picGame.Line (CenterX - 120, CenterY - 60)-(CenterX + 120, CenterY + 60), RGB(100, 100, 200), B
    picGame.Line (CenterX - 118, CenterY - 58)-(CenterX + 118, CenterY + 58), RGB(60, 60, 120), B

    ' PAUSED text
    picGame.FontBold = True
    picGame.FontSize = 24
    If Int(Timer * 2) Mod 2 = 0 Then
        picGame.ForeColor = RGB(255, 255, 0)
    Else
        picGame.ForeColor = RGB(200, 200, 0)
    End If
    picGame.CurrentX = CenterX - 60
    picGame.CurrentY = CenterY - 45
    picGame.Print "PAUSED"

    ' Instructions
    picGame.FontSize = 10
    picGame.FontBold = False
    picGame.ForeColor = RGB(200, 200, 200)
    picGame.CurrentX = CenterX - 80
    picGame.CurrentY = CenterY + 5
    picGame.Print "Press P to Resume"

    picGame.ForeColor = RGB(150, 150, 150)
    picGame.CurrentX = CenterX - 70
    picGame.CurrentY = CenterY + 30
    picGame.Print "S = Toggle Sound"

    picGame.Refresh
End Sub

Private Sub DrawTitleScreen()
    Dim i As Integer
    Dim CenterX As Single
    Dim CenterY As Single
    Dim TextColor As Long
    Dim y As Single

    CenterX = picGame.ScaleWidth / 2
    CenterY = picGame.ScaleHeight / 2

    ' Clear screen
    picGame.Cls

    ' Draw animated stars
    For i = 1 To 100
        Stars(i).X = Stars(i).X - Stars(i).Speed
        If Stars(i).X < 0 Then
            Stars(i).X = picGame.ScaleWidth
            Stars(i).Y = Rnd * picGame.ScaleHeight
        End If
        picGame.PSet (Stars(i).X, Stars(i).Y), RGB(Stars(i).Brightness, Stars(i).Brightness, Stars(i).Brightness)
    Next i

    ' Draw ground with structures
    DrawMountains

    ' Draw title panel
    picGame.Line (CenterX - 220, 30)-(CenterX + 220, 110), RGB(0, 0, 80), BF
    picGame.Line (CenterX - 220, 30)-(CenterX + 220, 110), RGB(100, 100, 255), B
    picGame.Line (CenterX - 218, 32)-(CenterX + 218, 108), RGB(50, 50, 150), B

    ' Title - PARSEC
    picGame.FontBold = True
    picGame.FontSize = 36
    If Int(Timer * 4) Mod 2 = 0 Then
        picGame.ForeColor = RGB(255, 255, 0)
    Else
        picGame.ForeColor = RGB(255, 200, 0)
    End If
    picGame.CurrentX = CenterX - 95
    picGame.CurrentY = 40
    picGame.Print "PARSEC"

    ' Subtitle
    picGame.FontSize = 10
    picGame.ForeColor = RGB(150, 150, 255)
    picGame.CurrentX = CenterX - 75
    picGame.CurrentY = 88
    picGame.Print "VB6 EDITION"

    ' Instructions panel
    picGame.Line (CenterX - 200, 130)-(CenterX + 200, 330), RGB(20, 20, 50), BF
    picGame.Line (CenterX - 200, 130)-(CenterX + 200, 330), RGB(80, 80, 150), B

    ' Instructions header
    picGame.FontSize = 14
    picGame.ForeColor = RGB(255, 255, 255)
    picGame.CurrentX = CenterX - 60
    picGame.CurrentY = 138
    picGame.Print "INSTRUCTIONS"

    ' Control instructions
    picGame.FontSize = 10
    picGame.FontBold = False
    y = 165

    picGame.ForeColor = RGB(0, 255, 255)
    picGame.CurrentX = CenterX - 180
    picGame.CurrentY = y
    picGame.Print "ARROW KEYS"
    picGame.ForeColor = RGB(200, 200, 200)
    picGame.CurrentX = CenterX + 20
    picGame.CurrentY = y
    picGame.Print "Move ship"
    y = y + 20

    picGame.ForeColor = RGB(0, 255, 255)
    picGame.CurrentX = CenterX - 180
    picGame.CurrentY = y
    picGame.Print "CTRL"
    picGame.ForeColor = RGB(200, 200, 200)
    picGame.CurrentX = CenterX + 20
    picGame.CurrentY = y
    picGame.Print "Fire laser"
    y = y + 20

    picGame.ForeColor = RGB(0, 255, 255)
    picGame.CurrentX = CenterX - 180
    picGame.CurrentY = y
    picGame.Print "1, 2, 3"
    picGame.ForeColor = RGB(200, 200, 200)
    picGame.CurrentX = CenterX + 20
    picGame.CurrentY = y
    picGame.Print "Lift speed (slow/med/fast)"
    y = y + 20

    picGame.ForeColor = RGB(0, 255, 255)
    picGame.CurrentX = CenterX - 180
    picGame.CurrentY = y
    picGame.Print "S"
    picGame.ForeColor = RGB(200, 200, 200)
    picGame.CurrentX = CenterX + 20
    picGame.CurrentY = y
    picGame.Print "Toggle sound"
    y = y + 25

    ' Game tips
    picGame.ForeColor = RGB(255, 255, 100)
    picGame.FontBold = True
    picGame.CurrentX = CenterX - 180
    picGame.CurrentY = y
    picGame.Print "TIPS:"
    picGame.FontBold = False
    y = y + 18

    picGame.ForeColor = RGB(255, 150, 150)
    picGame.CurrentX = CenterX - 180
    picGame.CurrentY = y
    picGame.Print "* Don't overheat your laser or you'll explode!"
    y = y + 16

    picGame.ForeColor = RGB(150, 255, 150)
    picGame.CurrentX = CenterX - 180
    picGame.CurrentY = y
    picGame.Print "* Fly through caves to collect FUEL pickups"
    y = y + 16

    picGame.ForeColor = RGB(150, 150, 255)
    picGame.CurrentX = CenterX - 180
    picGame.CurrentY = y
    picGame.Print "* Destroy asteroids between enemy waves"

    ' High score display
    picGame.Line (CenterX - 100, 340)-(CenterX + 100, 370), RGB(40, 40, 0), BF
    picGame.Line (CenterX - 100, 340)-(CenterX + 100, 370), RGB(150, 150, 0), B
    picGame.FontSize = 12
    picGame.ForeColor = RGB(255, 215, 0)
    picGame.CurrentX = CenterX - 90
    picGame.CurrentY = 348
    picGame.Print "HIGH SCORE: " & Format(HighScore, "#,##0")

    ' Press space prompt (flashing)
    If Int(Timer * 2) Mod 2 = 0 Then
        picGame.FontSize = 14
        picGame.FontBold = True
        picGame.ForeColor = RGB(0, 255, 0)
        picGame.CurrentX = CenterX - 100
        picGame.CurrentY = picGame.ScaleHeight - 60
        picGame.Print "PRESS SPACE TO START"
    End If

    ' Copyright/credit
    picGame.FontSize = 8
    picGame.FontBold = False
    picGame.ForeColor = RGB(100, 100, 100)
    picGame.CurrentX = CenterX - 120
    picGame.CurrentY = picGame.ScaleHeight - 25
    picGame.Print "Based on Parsec for TI-99/4A (1982)"

    picGame.Refresh
End Sub

Private Sub DrawGameOverScreen()
    Dim i As Integer
    Dim CenterX As Single
    Dim CenterY As Single
    Dim FlashColor As Long
    Dim TextY As Single

    CenterX = picGame.ScaleWidth / 2
    CenterY = picGame.ScaleHeight / 2

    ' Clear and draw background
    picGame.Cls

    ' Draw stars (slowed down)
    For i = 1 To 100
        Stars(i).X = Stars(i).X - Stars(i).Speed * 0.3
        If Stars(i).X < 0 Then
            Stars(i).X = picGame.ScaleWidth
            Stars(i).Y = Rnd * picGame.ScaleHeight
        End If
        picGame.PSet (Stars(i).X, Stars(i).Y), RGB(Stars(i).Brightness, Stars(i).Brightness, Stars(i).Brightness)
    Next i

    ' Draw ground (dimmed)
    DrawMountains

    ' Draw remaining explosions
    DrawExplosions

    ' Flashing effect for text
    If Int(Timer * 3) Mod 2 = 0 Then
        FlashColor = RGB(255, 50, 50)
    Else
        FlashColor = RGB(255, 150, 150)
    End If

    ' Draw dark panel behind text
    picGame.Line (CenterX - 180, CenterY - 100)-(CenterX + 180, CenterY + 120), RGB(20, 20, 40), BF
    picGame.Line (CenterX - 180, CenterY - 100)-(CenterX + 180, CenterY + 120), RGB(100, 100, 150), B
    picGame.Line (CenterX - 178, CenterY - 98)-(CenterX + 178, CenterY + 118), RGB(60, 60, 100), B

    ' "GAME OVER" title
    picGame.ForeColor = FlashColor
    picGame.FontSize = 24
    picGame.FontBold = True
    picGame.CurrentX = CenterX - 85
    picGame.CurrentY = CenterY - 80
    picGame.Print "GAME OVER"

    ' Score display
    picGame.ForeColor = RGB(255, 255, 255)
    picGame.FontSize = 14
    TextY = CenterY - 30

    picGame.CurrentX = CenterX - 80
    picGame.CurrentY = TextY
    picGame.Print "FINAL SCORE"

    picGame.ForeColor = RGB(255, 255, 0)
    picGame.FontSize = 18
    picGame.CurrentX = CenterX - 70
    picGame.CurrentY = TextY + 25
    picGame.Print Format(Score, "#,##0")

    ' Level reached
    picGame.ForeColor = RGB(150, 255, 150)
    picGame.FontSize = 12
    picGame.CurrentX = CenterX - 60
    picGame.CurrentY = TextY + 55
    picGame.Print "LEVEL REACHED: " & Level

    ' High score notification
    If Score >= HighScore And Score > 0 Then
        picGame.ForeColor = RGB(255, 215, 0)  ' Gold
        picGame.FontSize = 14
        picGame.CurrentX = CenterX - 80
        picGame.CurrentY = TextY + 80
        If Int(Timer * 5) Mod 2 = 0 Then
            picGame.Print "NEW HIGH SCORE!"
        End If
    Else
        picGame.ForeColor = RGB(150, 150, 150)
        picGame.FontSize = 10
        picGame.CurrentX = CenterX - 65
        picGame.CurrentY = TextY + 80
        picGame.Print "HIGH SCORE: " & Format(HighScore, "#,##0")
    End If

    ' Press space prompt
    picGame.ForeColor = RGB(100, 200, 255)
    picGame.FontSize = 10
    If Int(Timer * 2) Mod 2 = 0 Then
        picGame.CurrentX = CenterX - 85
        picGame.CurrentY = CenterY + 95
        picGame.Print "PRESS SPACE TO PLAY AGAIN"
    End If

    ' Draw decorative ship icons for lives lost
    Dim shipX As Single
    shipX = CenterX - 60
    picGame.ForeColor = RGB(100, 100, 100)
    picGame.FontSize = 8
    picGame.CurrentX = CenterX - 35
    picGame.CurrentY = CenterY - 95
    picGame.Print "* * *"

    picGame.Refresh
End Sub

Private Sub UpdateHUD()
    lblScore.Caption = "SCORE: " & Format(Score, "#,##0")
    lblFuel.Caption = "FUEL: " & Format(Fuel, "0") & "%"
    lblLevel.Caption = "LEVEL: " & Level
    lblLives.Caption = "SHIPS: " & Lives
    lblHighScore.Caption = "HIGH: " & Format(HighScore, "#,##0")

    ' Fuel color warning
    If Fuel < 20 Then
        lblFuel.ForeColor = RGB(255, 0, 0)
    ElseIf Fuel < 50 Then
        lblFuel.ForeColor = RGB(255, 255, 0)
    Else
        lblFuel.ForeColor = RGB(0, 255, 0)
    End If

    ' Laser heat indicator
    Dim HeatBar As String
    Dim HeatPercent As Integer
    HeatPercent = Int(LaserHeat / MAX_HEAT * 20)
    HeatBar = String(HeatPercent, "|") & String(20 - HeatPercent, "-")

    If LaserOverheated Then
        lblHeat.Caption = "LASER: [" & HeatBar & "] OVERHEATED!"
        lblHeat.ForeColor = RGB(255, 0, 0)
    ElseIf LaserHeat > 70 Then
        lblHeat.Caption = "LASER: [" & HeatBar & "] WARNING!"
        lblHeat.ForeColor = RGB(255, 255, 0)
    Else
        lblHeat.Caption = "LASER: [" & HeatBar & "] OK"
        lblHeat.ForeColor = RGB(0, 255, 0)
    End If

    Dim SoundStatus As String
    If SoundEnabled Then
        SoundStatus = "ON"
    Else
        SoundStatus = "OFF"
    End If
    lblHeat.Caption = lblHeat.Caption & "     LIFT: " & LiftSpeed & "     WAVE: " & CurrentWave & "/6     SOUND: " & SoundStatus
End Sub

Private Sub LoadHighScore()
    On Error Resume Next
    Dim FileNum As Integer
    FileNum = FreeFile

    Open HighScoreFile For Input As #FileNum
    Input #FileNum, HighScore
    Close #FileNum

    If Err.Number <> 0 Then
        HighScore = 0
    End If
End Sub

Private Sub SaveHighScore()
    On Error Resume Next
    Dim FileNum As Integer
    FileNum = FreeFile

    Open HighScoreFile For Output As #FileNum
    Write #FileNum, HighScore
    Close #FileNum
End Sub

Private Sub Form_Unload(Cancel As Integer)
    tmrGame.Enabled = False
    tmrSpawn.Enabled = False
    tmrEnemyFire.Enabled = False
    tmrRefuel.Enabled = False
End Sub
