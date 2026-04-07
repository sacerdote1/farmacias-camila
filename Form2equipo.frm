VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form Form1 
   BackColor       =   &H00C0FFC0&
   Caption         =   "Form1"
   ClientHeight    =   9120
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   18855
   FillStyle       =   0  'Solid
   LinkTopic       =   "Form1"
   ScaleHeight     =   9120
   ScaleWidth      =   18855
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox TextFech 
      DataField       =   "Fecha"
      DataSource      =   "Adodc1"
      Height          =   495
      Left            =   15600
      TabIndex        =   25
      Top             =   360
      Width           =   2775
   End
   Begin VB.TextBox Text3 
      Height          =   495
      Left            =   2640
      TabIndex        =   24
      Text            =   "Text3"
      Top             =   6120
      Width           =   4695
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   375
      Left            =   2760
      Top             =   8280
      Width           =   2895
      _ExtentX        =   5106
      _ExtentY        =   661
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   2
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   $"Form2equipo.frx":0000
      OLEDBString     =   $"Form2equipo.frx":0091
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "Equipos"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "Form2equipo.frx":0122
      CausesValidation=   0   'False
      Height          =   4815
      Left            =   7440
      TabIndex        =   23
      Top             =   2880
      Width           =   11175
      _ExtentX        =   19711
      _ExtentY        =   8493
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   25
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Ebrima"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   17418
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   17418
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton Command4 
      Caption         =   "Guardar y Actualizar"
      BeginProperty Font 
         Name            =   "Ebrima"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   13560
      TabIndex        =   22
      Top             =   1680
      Width           =   1575
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Eliminar"
      BeginProperty Font 
         Name            =   "Ebrima"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   11880
      TabIndex        =   21
      Top             =   1680
      Width           =   1575
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Agregar"
      BeginProperty Font 
         Name            =   "Ebrima"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   10080
      TabIndex        =   20
      Top             =   1680
      Width           =   1575
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Regresar"
      BeginProperty Font 
         Name            =   "Ebrima"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   8280
      TabIndex        =   19
      Top             =   1680
      Width           =   1575
   End
   Begin VB.TextBox Text2 
      BeginProperty Font 
         Name            =   "Ebrima"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   2280
      TabIndex        =   18
      Top             =   7560
      Width           =   3855
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "Ebrima"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   2640
      TabIndex        =   16
      Top             =   6840
      Width           =   4695
   End
   Begin VB.ComboBox Combo1 
      BeginProperty Font 
         Name            =   "Ebrima"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      ItemData        =   "Form2equipo.frx":0137
      Left            =   2640
      List            =   "Form2equipo.frx":0159
      Style           =   2  'Dropdown List
      TabIndex        =   15
      Top             =   1800
      Width           =   4695
   End
   Begin VB.ComboBox Combo6 
      BeginProperty Font 
         Name            =   "Ebrima"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   2640
      Style           =   2  'Dropdown List
      TabIndex        =   13
      Top             =   5400
      Width           =   4695
   End
   Begin VB.ComboBox Combo5 
      BeginProperty Font 
         Name            =   "Ebrima"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   2640
      Style           =   2  'Dropdown List
      TabIndex        =   12
      Top             =   4680
      Width           =   4695
   End
   Begin VB.ComboBox Combo4 
      DataField       =   "D"
      BeginProperty Font 
         Name            =   "Ebrima"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   2640
      Style           =   2  'Dropdown List
      TabIndex        =   11
      Top             =   3960
      Width           =   4695
   End
   Begin VB.ComboBox Combo3 
      DataField       =   "Procesador"
      BeginProperty Font 
         Name            =   "Ebrima"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   2640
      Style           =   2  'Dropdown List
      TabIndex        =   10
      Top             =   3240
      Width           =   4695
   End
   Begin VB.ComboBox Combo2 
      BeginProperty Font 
         Name            =   "Ebrima"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   2640
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   2520
      Width           =   4695
   End
   Begin VB.Label Label11 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Tipo de Falla"
      DataSource      =   "Adodc2"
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
      Left            =   120
      TabIndex        =   17
      Top             =   7560
      Width           =   2175
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha de Ingreso"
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
      Left            =   12960
      TabIndex        =   14
      Top             =   360
      Width           =   2535
   End
   Begin VB.Label Label9 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Camila"
      DataSource      =   "Adodc2"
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
      Left            =   120
      TabIndex        =   8
      Top             =   6840
      Width           =   2535
   End
   Begin VB.Label Label8 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Tipo de Equipo"
      DataSource      =   "Adodc2"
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
      Left            =   120
      TabIndex        =   7
      Top             =   6120
      Width           =   2535
   End
   Begin VB.Label Label7 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Estado"
      DataSource      =   "Adodc2"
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
      Left            =   120
      TabIndex        =   6
      Top             =   5400
      Width           =   2535
   End
   Begin VB.Label Label6 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "RAM"
      DataSource      =   "Adodc2"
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
      Left            =   120
      TabIndex        =   5
      Top             =   4680
      Width           =   2535
   End
   Begin VB.Label Label5 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Disco Duro"
      DataSource      =   "Adodc2"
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
      Left            =   120
      TabIndex        =   4
      Top             =   3960
      Width           =   2535
   End
   Begin VB.Label Label4 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Procesador"
      DataSource      =   "Adodc2"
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
      Left            =   120
      TabIndex        =   3
      Top             =   3240
      Width           =   2535
   End
   Begin VB.Label Label3 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Tipo"
      DataSource      =   "Adodc2"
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
      Left            =   120
      TabIndex        =   2
      Top             =   2520
      Width           =   2535
   End
   Begin VB.Label Label2 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Marca"
      DataSource      =   "Adodc2"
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
      Left            =   120
      TabIndex        =   1
      Top             =   1800
      Width           =   2535
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "EQUIPO"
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
      Left            =   480
      TabIndex        =   0
      Top             =   360
      Width           =   3015
   End
   Begin VB.Shape Shape1 
      BackStyle       =   1  'Opaque
      Height          =   1335
      Left            =   0
      Top             =   0
      Width           =   20295
   End
   Begin VB.Image Image1 
      Height          =   9600
      Left            =   -1320
      Picture         =   "Form2equipo.frx":01A0
      Stretch         =   -1  'True
      Top             =   0
      Width           =   20280
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
Home1.Show
Unload Me
End Sub

Private Sub Command2_Click()
     Combo1.ListIndex = -1
    Combo2.ListIndex = -1
    Combo3.ListIndex = -1
    Combo4.ListIndex = -1
    Combo5.ListIndex = -1
    Combo6.ListIndex = -1
    Text3.Text = ""

   Text1.Text = ""
   Text2.Text = ""

    MsgBox "Listo para agregar un nuevo equipo", vbInformation, "Sistema"

    Combo1.SetFocus
End Sub

Private Sub Command3_Click()
If Adodc1.Recordset.RecordCount = 0 Then
    MsgBox "No hay registros para eliminar"
    Exit Sub
End If

If MsgBox("¿Seguro que desea eliminar este registro?", vbYesNo + vbQuestion, "Eliminar") = vbYes Then
    
    Adodc1.Recordset.Delete
    Adodc1.Recordset.Requery
    
    MsgBox "Registro eliminado correctamente"

End If
End Sub

Private Sub Command4_Click()
Adodc1.Recordset.AddNew

Adodc1.Recordset!Marca = Combo1.Text
Adodc1.Recordset!Tipo_Equipo = Combo2.Text
Adodc1.Recordset!Procesador = Combo3.Text
Adodc1.Recordset!Disco_Duro = Combo4.Text
Adodc1.Recordset!RAM = Combo5.Text
Adodc1.Recordset!Estado = Combo6.Text
Adodc1.Recordset!Falla = Text2.Text
Adodc1.Recordset!Camila = Text1.Text


Adodc1.Recordset.Update
Adodc1.Refresh
MsgBox "Datos guardados correctamente en Access", vbInformation, "Sistema"
End Sub



Private Sub Form_Load()
Combo2.AddItem "Laptop"
Combo2.AddItem "Pc de escritorio"
Combo2.AddItem "Celular"

Combo3.AddItem "Intel Core i3"
Combo3.AddItem "Intel Core i5"
Combo3.AddItem "Intel Core i7"
Combo3.AddItem "Intel Core i9"
Combo3.AddItem "Intel Pentium"
Combo3.AddItem "Intel Celebron"
Combo3.AddItem "AMD Ryzen 3"
Combo3.AddItem "AMD Ryzen 5"
Combo3.AddItem "AMD Ryzen 7"
Combo3.AddItem "AMD Ryzen 9"
Combo3.AddItem "AMD Athlon"
Combo3.AddItem "Exynos 850 (Samsung)"
Combo3.AddItem "Exynos 9611 (Samsung)"
Combo3.AddItem "Exynos 980 (Samsung)"
Combo3.AddItem "Exynos 2100 (Samsung)"
Combo3.AddItem "Snapdragon 680 (Samsung)"
Combo3.AddItem "Snapdragon 695 (Samsung"
Combo3.AddItem "Snapdragon 8 Gen series"

Combo4.AddItem "128 GB SSD"
Combo4.AddItem "256 GB SSD"
Combo4.AddItem "512 GB SSD"
Combo4.AddItem "1 TB SSD"
Combo4.AddItem "500 GB HDD"
Combo4.AddItem "1 TB HDD"
Combo4.AddItem "2 TB HDD"

Combo5.AddItem "4 GB(Computadora)"
Combo5.AddItem "8 GB(Computadoa)"
Combo5.AddItem "16 GB(Computadora)"
Combo5.AddItem "32 GB(Computadoa)"
Combo5.AddItem "64 GB(Computadora)"
Combo5.AddItem "2 GB(Celular)"
Combo5.AddItem "3 GB(Celular)"
Combo5.AddItem "4 GB(Celular)"
Combo5.AddItem "6 GB(Celular)"
Combo5.AddItem "8 GB(Celular)"
Combo5.AddItem "12 GB(Celular)"

Combo6.AddItem "En revisión"
Combo6.AddItem "En reparación"
Combo6.AddItem "En espera de repuesto"
Combo6.AddItem "Reparado"
Combo6.AddItem "Entregado"


Adodc1.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\Inventario.mdb;"
Adodc1.Refresh

End Sub

