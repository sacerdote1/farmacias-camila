VERSION 5.00
Begin VB.Form frmLogin 
   Caption         =   "Form2"
   ClientHeight    =   8775
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   17520
   LinkTopic       =   "Form2"
   ScaleHeight     =   8775
   ScaleWidth      =   17520
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdEntrar 
      Caption         =   "ENTRAR"
      Height          =   975
      Left            =   840
      TabIndex        =   4
      Top             =   6600
      Width           =   3735
   End
   Begin VB.TextBox txtClave 
      Height          =   975
      IMEMode         =   3  'DISABLE
      Left            =   4680
      PasswordChar    =   "*"
      TabIndex        =   3
      Top             =   2880
      Width           =   4455
   End
   Begin VB.TextBox txtUsuario 
      Height          =   855
      Left            =   4560
      TabIndex        =   1
      Top             =   600
      Width           =   4455
   End
   Begin VB.Label lblClave 
      Caption         =   "Contraseña"
      BeginProperty Font 
         Name            =   "Nirmala Text"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   240
      TabIndex        =   2
      Top             =   3000
      Width           =   3975
   End
   Begin VB.Label lblUsuario 
      Caption         =   "Usuario"
      BeginProperty Font 
         Name            =   "Nirmala Text"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   240
      TabIndex        =   0
      Top             =   720
      Width           =   3855
   End
End
Attribute VB_Name = "frmLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdEntrar_Click()

If Trim(txtUsuario.Text) = "Camila" And Trim(txtClave.Text) = "1234" Then
    
    MsgBox "Bienvenido"
    Home1.Show
    Me.Hide

Else
    MsgBox "Usuario o contraseña incorrectos"

End If

End Sub
