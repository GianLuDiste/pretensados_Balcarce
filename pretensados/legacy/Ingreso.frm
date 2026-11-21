VERSION 5.00
Begin VB.Form Ingreso 
   Appearance      =   0  'Flat
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Ingreso al Sistema"
   ClientHeight    =   3165
   ClientLeft      =   2070
   ClientTop       =   1545
   ClientWidth     =   4350
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H80000008&
   Icon            =   "Ingreso.frx":0000
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   3165
   ScaleWidth      =   4350
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   3015
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   4095
      Begin VB.CommandButton Command2 
         Appearance      =   0  'Flat
         Caption         =   "&Cancelar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1560
         TabIndex        =   5
         Top             =   2400
         Width           =   1215
      End
      Begin VB.TextBox Text4 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   360
         IMEMode         =   3  'DISABLE
         Left            =   1680
         MaxLength       =   10
         PasswordChar    =   "*"
         TabIndex        =   3
         Text            =   "1234567890"
         Top             =   1560
         Width           =   1215
      End
      Begin VB.ComboBox Combo1 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   720
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   960
         Width           =   2895
      End
      Begin VB.Image Image1 
         Height          =   240
         Left            =   360
         Picture         =   "Ingreso.frx":23D2
         Top             =   960
         Width           =   240
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Contraseña"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   720
         TabIndex        =   4
         Top             =   1560
         Width           =   810
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Usuario"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   720
         TabIndex        =   2
         Top             =   720
         Width           =   540
      End
   End
End
Attribute VB_Name = "Ingreso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Usu As Recordset
Dim UserPW As String

Private Sub Combo1_GotFocus()
    Foco Combo1
End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        UserPW = ""
        BComboSG Me, Combo1, "Usuarios", "Descripcion", "Codigo", 2, "", Usu
        If Combo1.Tag <> "" Then Text4.SetFocus
    End If
End Sub

Private Sub Command2_Click()
    End
End Sub

Private Sub Form_Activate()
    Combo1.SetFocus
End Sub

Private Sub Form_Load()
    If App.PrevInstance Then
        MsgBox "La aplicación ya está en uso", vbCritical
        End
    End If
    
    AppPath = App.Path
    AppPath = IIf(Right(AppPath, 1) = "\", AppPath, AppPath & "\")
    L = Len(AppPath)
    
    'Obtengo path de datos y de reportes
    DataPath = AppPath
    RptPath = AppPath
    Set DB = OpenDatabase(DataPath & "PretBalcarce.MDB")
    Set SG = OpenDatabase(DataPath & "\Seguridad\Seguridad.MDB")
    Set IM = OpenDatabase("C:\Temp\Impresion.MDB")

    VerConfig

    Limpiar
    
    
    Set Usu = SG.OpenRecordset("USUARIOS")
        Usu.Index = "Codigo"
    Lleno Usu, Combo1, "Descripcion"
End Sub

Private Sub Limpiar()
    gbUser = ""
    gbNivel = 0
    Text4.Text = ""
    UserPW = ""
    Combo1.Tag = ""
End Sub

Private Sub Text4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text4.Text = UCase$(Text4.Text)
        ValidarDatos
        If EncontroVal = 0 Then
            If Text4.Text = UserPW Then
                Usu.Index = "Codigo"
                Usu.Seek "=", gbUser
                If Not Usu.NoMatch Then
                    If Text4.Text = UCase$(Usu("Password")) Then
                       ' Usu.Edit
                       ' Usu("Estado") = "A"
                       ' Usu.Update
                       
                        Set qAct = SG.QueryDefs("Activar_Usuario")
                        qAct!Cod = gbUser
                        qAct.Execute
                       
                        Me.Hide
                        Principio.Label1.Caption = Combo1
                        Principio.Show 1
                    Else
                        Text4.Text = "": MsgBox "Contraseña Incorrecta", 16
                    End If
                End If
            Else
                Text4.Text = "": MsgBox "Contraseña Incorrecta", 16
            End If
        End If
    End If
End Sub

Private Sub ValidarDatos()
    UserPW = ""
   
    Valido Me, Usu, "Descripcion", Combo1.Text, "Codigo", Combo1
    If EncontroVal = 1 Then
        Combo1.Tag = ""
        Combo1.ListIndex = -1
        Combo1.SetFocus
        Exit Sub
    Else
        Usu.Index = "Codigo"
        Usu.Seek "=", Combo1.Tag
        If Not Usu.NoMatch Then
            UserPW = UCase$(Usu("Password"))
            gbUser = Usu("Codigo")
            gbNivel = IIf(Usu("Nivel") <> "", Usu("Nivel"), 0)
        Else
            Combo1.Tag = ""
            Combo1.ListIndex = -1
            Combo1.SetFocus
            Exit Sub
            
        End If
    End If
End Sub

