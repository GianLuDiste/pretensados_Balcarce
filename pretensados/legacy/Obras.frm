VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form Obras 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Obras"
   ClientHeight    =   5100
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7470
   Icon            =   "Obras.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5100
   ScaleWidth      =   7470
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   3615
      Index           =   0
      Left            =   240
      TabIndex        =   10
      Top             =   240
      Width           =   6975
      Begin VB.TextBox Text2 
         Height          =   285
         Left            =   360
         MaxLength       =   50
         TabIndex        =   1
         Text            =   "Text2"
         Top             =   1320
         Width           =   6135
      End
      Begin VB.OptionButton Option2 
         Caption         =   "FINALIZADA"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   4200
         TabIndex        =   5
         Top             =   2880
         Width           =   1815
      End
      Begin VB.OptionButton Option1 
         Caption         =   "INICIADA"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2280
         TabIndex        =   4
         Top             =   2880
         Width           =   1695
      End
      Begin VB.TextBox IntText1 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   1440
         TabIndex        =   0
         Text            =   "0"
         ToolTipText     =   "Número Interno"
         Top             =   480
         Width           =   1215
      End
      Begin MSMask.MaskEdBox DateText1 
         Height          =   300
         Left            =   2280
         TabIndex        =   2
         ToolTipText     =   "Fecha de la OC"
         Top             =   2040
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/9999"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox DateText2 
         Height          =   300
         Left            =   4560
         TabIndex        =   3
         ToolTipText     =   "Fecha de entrega"
         Top             =   2040
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Enabled         =   0   'False
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/9999"
         PromptChar      =   "_"
      End
      Begin VB.Label Label8 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Descripción / Detalle"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   360
         TabIndex        =   18
         Top             =   1080
         Width           =   1500
      End
      Begin VB.Label Label19 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Estado"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   1080
         TabIndex        =   17
         Top             =   2880
         Width           =   495
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha de fin"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   3480
         TabIndex        =   16
         Top             =   2040
         Width           =   885
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha de inicio"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   1080
         TabIndex        =   15
         Top             =   2040
         Width           =   1080
      End
      Begin VB.Label Label14 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "< 0 = Nueva Obra >"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3000
         TabIndex        =   13
         Top             =   480
         Width           =   1410
      End
      Begin VB.Label Label28 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "N° Interno"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   360
         TabIndex        =   12
         Top             =   480
         Width           =   885
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "- NUEVA OBRA -"
         BeginProperty Font 
            Name            =   "Fixedsys"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   225
         Left            =   4800
         TabIndex        =   11
         Top             =   480
         Visible         =   0   'False
         Width           =   1680
      End
   End
   Begin VB.Frame Frame4 
      Height          =   855
      Left            =   240
      TabIndex        =   14
      Top             =   3960
      Width           =   6975
      Begin VB.CommandButton Command3D2 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   2970
         Picture         =   "Obras.frx":0A02
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Cancelar"
         Top             =   240
         Width           =   690
      End
      Begin VB.CommandButton Command3D1 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   2250
         Picture         =   "Obras.frx":0D0C
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "Guardar los cambios"
         Top             =   240
         Width           =   690
      End
      Begin VB.CommandButton Command3D3 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   3690
         Picture         =   "Obras.frx":0D8D
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "Borrar"
         Top             =   240
         Width           =   735
      End
      Begin VB.CommandButton Command3D4 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   4410
         Picture         =   "Obras.frx":1317
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Consultar"
         Top             =   240
         Width           =   735
      End
   End
End
Attribute VB_Name = "Obras"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Obra As Recordset
Dim Contador As Recordset
Dim Permiso As String
Private Sub Alta()
    Command3D1.Enabled = True
    Command3D2.Enabled = True
    Command3D3.Enabled = False
    Command3D4.Enabled = False
    Label1.Visible = True
    '-----------------------------------------------------
    Option1.Value = True
    Option2.Value = False
    '-----------------------------------------------------
End Sub


Private Sub Grabar()
'    If IntText1.Text = 0 Then
'        If InStr(Permiso, "A") = 0 Then
'            MsgBox "No tiene autorización para dar de Alta", vbCritical
'            Exit Sub
'        End If
'    Else
'        If InStr(Permiso, "M") = 0 Then
'            MsgBox "No tiene autorización para Modificar", vbCritical
'            Exit Sub
'        End If
'    End If
        
    
    On Error GoTo ErrorHandler
    DBEngine.BeginTrans
    If IntText1.Text = 0 Then
        'Contador------------------------
        Contador.MoveFirst
        X = Contador("Ultimo")
        X = X + 1
        Contador.Edit
        Contador("Ultimo") = X
        Contador.Update
        IntText1.Text = X
        '--------------------------------
        Obra.AddNew
        Obra("IdObra") = IntText1   '<<<
        Obra("Estado") = "I"
    Else
        Obra.Index = "IdObra"    '<<<
        Obra.Seek "=", Trim(IntText1)     '<<<
        Obra.Edit '<<<
    End If
    If IsDate(DateText1) Then
        Obra("Fecha_Inicio") = DateText1
    Else
        Obra("Fecha_Inicio") = Null
    End If
    Obra("Descripcion") = Text2.Text
    Obra.Update  '<<<
    '---------------------------------------------
    
    DBEngine.CommitTrans
    MsgBox "Obra Nº: " & IntText1, 64
    Command3D2_Click
    Exit Sub

ErrorHandler:
    MsgBox "Operación Anulada", 16
    DBEngine.Rollback
    Command3D2_Click
    Exit Sub
End Sub

Private Sub Limpiar()
    Label1.Visible = False
    IntText1.Locked = False: IntText1.Text = 0
    Text2 = ""
    BorroFechaL DateText1
    BorroFechaL DateText2
    Option1.Value = False
    Option2.Value = False
    '-------------------------------
    Command3D1.Enabled = False
    Command3D2.Enabled = False
    Command3D3.Enabled = False
    Command3D4.Enabled = True
End Sub


Private Sub TraerDatos()
    Command3D1.Enabled = True
    Command3D2.Enabled = True
    Command3D3.Enabled = True
    Command3D4.Enabled = False
    '-------------------------------------------------------
    'Campos <<<
    IntText1 = Obra("IdObra")
    If IsDate(Obra("Fecha_Inicio")) Then DateText1.Text = Format(Obra("Fecha_inicio"), "dd/mm/yyyy")
    If IsDate(Obra("Fecha_Fin")) Then DateText2.Text = Format(Obra("Fecha_Fin"), "dd/mm/yyyy")
    If Obra("Descripcion") <> "" Then Text2.Text = Obra("Descripcion")
    Select Case Obra("Estado")
        Case "I"
            Option1.Value = True
        Case "F"
            Option2.Value = True
    End Select
End Sub

Private Sub ValidarDatos()
    If Not IsDate(DateText1) Then
        BorroFechaL DateText1
        EncontroVal = 1
        DateText1.SetFocus
        Exit Sub
    End If
 '   If DateText2 <> "__/__/____" Then
 '       If Not IsDate(DateText2) Then
 '           BorroFechaL DateText2
 '           EncontroVal = 1
 '           DateText2.SetFocus
 '           Exit Sub
 '       End If
 '   End If
End Sub

Private Sub Verificar()
End Sub












Private Sub Command3D1_Click()
    EncontroVal = 0
    ValidarDatos
    If EncontroVal = 0 Then Grabar
End Sub


Private Sub Command3D2_Click()
    Limpiar
    IntText1.SetFocus
End Sub

Private Sub Command3D3_Click()
'        If InStr(Permiso, "B") = 0 Then
'            MsgBox "No tiene autorización para Borrar", vbCritical
'            Exit Sub
'        End If
    
    
    EncontroVal = 0
    Verificar
    If EncontroVal = 0 Then
        res = MsgBox("¿ Confirma borrar la Obra ?", 36)
        If res = 6 Then
            On Error GoTo ErrorHandlerB
            DBEngine.BeginTrans
            DB.Execute "Delete * from [OBRA] where [IdObra] = " & IntText1
            DBEngine.CommitTrans
            Command3D2_Click
        Else
            Exit Sub
        End If
    Else
        MsgBox "No puede eliminarse", 16
    End If
    Exit Sub
    
ErrorHandlerB:
    MsgBox "Operación Anulada", 16
    DBEngine.Rollback
    Command3D2_Click
    Exit Sub
End Sub


Private Sub Command3D4_Click()
    gOC = 0
    BusqObra.Show 1
    If gOC > 0 Then
        IntText1 = gOC
        IntText1_KeyPress (13)
    End If
End Sub


Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText1 <> "" Then
            If IsDate(DateText1) Then
                If Command3D1.Enabled = True Then Command3D1.SetFocus
            Else
                BorroFechaL DateText1
            End If
        End If
    End If
End Sub


Private Sub DateText2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText2 <> "" Then
            If IsDate(DateText2) Then
                If Command3D1.Enabled = True Then Command3D1.SetFocus
            Else
                BorroFechaL DateText2
            End If
        End If
    End If
End Sub





Private Sub Form_Activate()
  '  If InStr(Permiso, "C") = 0 Then
  '      MsgBox "No tiene autorización para Consultar", vbCritical
  '      Unload Me
  '  End If
End Sub

Private Sub Form_Load()
    Set Obra = DB.OpenRecordset("Obras")
    Set Contador = DB.OpenRecordset("Contador_Obras")
    Limpiar
    'Permiso = qPermisos(gbNivel, "PED01")
End Sub




Private Sub IntText1_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub IntText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(IntText1) Then
            Obra.Index = "IdObra"
            Obra.Seek "=", IntText1
            If Obra.NoMatch Then
                IntText1.Text = 0
                IntText1.Locked = True
                Alta
                Text2.SetFocus
                Exit Sub
            Else
                IntText1.Locked = True
                Label1.Visible = False
                TraerDatos
                Command3D2.SetFocus
            End If
        Else
            IntText1 = 0
        End If
    End If
End Sub









Private Sub Text2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text2.Text <> "" Then DateText1.SetFocus
    End If
End Sub


