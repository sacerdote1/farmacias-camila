VERSION 5.00
Begin VB.Form Home1 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00C0FFC0&
   Caption         =   "Home"
   ClientHeight    =   8085
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   13605
   LinkTopic       =   "Form1"
   ScaleHeight     =   8085
   ScaleWidth      =   13605
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      BackColor       =   &H00FFFFFF&
      Cancel          =   -1  'True
      Caption         =   "EQUIPOS"
      BeginProperty Font 
         Name            =   "Ebrima"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   3960
      MaskColor       =   &H00FFFFFF&
      MousePointer    =   4  'Icon
      TabIndex        =   2
      Top             =   5880
      Width           =   2655
   End
   Begin VB.CommandButton Command2 
      Caption         =   "INVENTARIO"
      BeginProperty Font 
         Name            =   "Ebrima"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   8520
      Picture         =   "Home.frx":0000
      TabIndex        =   3
      Top             =   5880
      Width           =   2655
   End
   Begin VB.Image Image2 
      BorderStyle     =   1  'Fixed Single
      Height          =   975
      Left            =   7200
      Picture         =   "Home.frx":1AB10
      Stretch         =   -1  'True
      Top             =   5880
      Width           =   1305
   End
   Begin VB.Image Image1 
      BorderStyle     =   1  'Fixed Single
      Height          =   975
      Left            =   2880
      Picture         =   "Home.frx":50CA5
      Stretch         =   -1  'True
      Top             =   5880
      Width           =   1080
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H0000FF00&
      BackStyle       =   1  'Opaque
      Height          =   615
      Index           =   3
      Left            =   1440
      Shape           =   5  'Rounded Square
      Top             =   1680
      Width           =   495
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H0000FF00&
      BackStyle       =   1  'Opaque
      Height          =   615
      Index           =   2
      Left            =   960
      Shape           =   5  'Rounded Square
      Top             =   1200
      Width           =   495
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H0000C000&
      BackStyle       =   1  'Opaque
      Height          =   615
      Index           =   1
      Left            =   1920
      Shape           =   5  'Rounded Square
      Top             =   1200
      Width           =   495
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H0000C000&
      BackStyle       =   1  'Opaque
      Height          =   615
      Index           =   0
      Left            =   1440
      Shape           =   5  'Rounded Square
      Top             =   720
      Width           =   495
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "INVENTARIO DEL ÁREA DE INFORMATICA"
      BeginProperty Font 
         Name            =   "Ebrima"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   3600
      TabIndex        =   1
      Top             =   1440
      Width           =   6495
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "FARMACIA CAMILA"
      BeginProperty Font 
         Name            =   "Ebrima"
         Size            =   26.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   4320
      TabIndex        =   0
      Top             =   720
      Width           =   5055
   End
   Begin VB.Shape Shape1 
      BackStyle       =   1  'Opaque
      Height          =   1575
      Index           =   0
      Left            =   0
      Top             =   720
      Width           =   13575
   End
   Begin VB.Image Image3 
      Height          =   8415
      Left            =   0
      Picture         =   "Home.frx":6B7B5
      Stretch         =   -1  'True
      Top             =   0
      Width           =   13815
   End
End
Attribute VB_Name = "Home1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Command1_Click()
Form1.Show
End Sub

Private Sub Command2_Click()
Form3.Show
End Sub

Private Sub Form_Load()
frmLogin.Show
Me.Hide
End Sub
