VERSION 5.00
Begin VB.Form FormNotifikasi 
   BackColor       =   &H0000FFFF&
   BorderStyle     =   0  'None
   Caption         =   "Notifikasi"
   ClientHeight    =   2055
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4455
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2055
   ScaleWidth      =   4455
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Timer Timer2 
      Interval        =   1
      Left            =   720
      Top             =   120
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   120
      Top             =   120
   End
   Begin VB.CommandButton cExit 
      BackColor       =   &H00FFFF80&
      Caption         =   "&Exit"
      Height          =   375
      Left            =   3480
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   0
      Width           =   975
   End
   Begin VB.Line Line5 
      BorderColor     =   &H00FF0000&
      BorderStyle     =   2  'Dash
      X1              =   120
      X2              =   4440
      Y1              =   1680
      Y2              =   1680
   End
   Begin VB.Label lblRiauKode 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "MEDIFIRST2000"
      BeginProperty Font 
         Name            =   "Arial Rounded MT Bold"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   180
      Left            =   3000
      TabIndex        =   2
      Top             =   1800
      Width           =   1305
   End
   Begin VB.Line Line4 
      BorderColor     =   &H00FF0000&
      BorderStyle     =   2  'Dash
      X1              =   4440
      X2              =   4440
      Y1              =   360
      Y2              =   2040
   End
   Begin VB.Line Line3 
      BorderColor     =   &H00FF0000&
      BorderStyle     =   2  'Dash
      X1              =   3480
      X2              =   0
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00FF0000&
      BorderStyle     =   2  'Dash
      X1              =   0
      X2              =   0
      Y1              =   0
      Y2              =   2040
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FF0000&
      BorderStyle     =   2  'Dash
      X1              =   0
      X2              =   4440
      Y1              =   2040
      Y2              =   2040
   End
   Begin VB.Label lblInfo 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ADA PASIEN RUJUKAN !"
      BeginProperty Font 
         Name            =   "Arial Rounded MT Bold"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   30
      TabIndex        =   0
      Top             =   840
      Width           =   4335
   End
End
Attribute VB_Name = "FormNotifikasi"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Declare Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
Dim TopUp As Boolean
Dim Times As Byte

Private Sub cExit_Click()
    TopUp = False
    Timer2.Enabled = True
End Sub

Private Sub Form_Load()
    Top = ((GetSystemMetrics(17) + GetSystemMetrics(4)) * Screen.TwipsPerPixelY)
    Left = (GetSystemMetrics(16) * Screen.TwipsPerPixelX) - Width
    TopUp = True
Times = Times + 10 'Hitung Mundur
Timer1.Enabled = True
Timer2.Enabled = True
End Sub

Private Sub Timer1_Timer()
Times = Times - 1
cExit.Caption = "&Exit " & Times
If Times = 0 Then
    TopUp = False
    Timer2.Enabled = True
End If
End Sub

Private Sub Timer2_Timer()
    Const S = 80 'Kecepatan Form Naik
    Dim v As Single
    v = (GetSystemMetrics(17) + GetSystemMetrics(4)) * Screen.TwipsPerPixelY
    
    If TopUp = True Then
        If Top - S <= v - Height Then
            Top = Top - (Top - (v - Height))
            Timer2.Enabled = False
        Else
            Top = Top - S
        End If
        
    Else
        Top = Top + S
        If Top >= v Then Unload Me
    End If
End Sub
