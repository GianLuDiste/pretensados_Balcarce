VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form Carteras 
   Appearance      =   0  'Flat
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6525
   ClientLeft      =   2130
   ClientTop       =   2055
   ClientWidth     =   5805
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
   HelpContextID   =   250
   Icon            =   "carteras.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6525
   ScaleWidth      =   5805
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command3D3 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   2880
      Picture         =   "carteras.frx":0A02
      Style           =   1  'Graphical
      TabIndex        =   21
      ToolTipText     =   "Borrar"
      Top             =   5760
      Width           =   690
   End
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   1440
      Picture         =   "carteras.frx":0F8C
      Style           =   1  'Graphical
      TabIndex        =   20
      ToolTipText     =   "Guardar los cambios"
      Top             =   5760
      Width           =   690
   End
   Begin VB.CommandButton Command3D2 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   2160
      Picture         =   "carteras.frx":100D
      Style           =   1  'Graphical
      TabIndex        =   19
      ToolTipText     =   "Cancelar las modificaciones"
      Top             =   5760
      Width           =   690
   End
   Begin VB.CommandButton cmdPrint 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   3600
      Picture         =   "carteras.frx":1317
      Style           =   1  'Graphical
      TabIndex        =   18
      ToolTipText     =   "Imprimir"
      Top             =   5760
      Width           =   690
   End
   Begin VB.ComboBox Combo3 
      Appearance      =   0  'Flat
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
      Left            =   1440
      Sorted          =   -1  'True
      TabIndex        =   4
      Text            =   "Combo3"
      Top             =   2040
      Width           =   3495
   End
   Begin VB.ComboBox Combo2 
      Appearance      =   0  'Flat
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
      Left            =   1440
      Sorted          =   -1  'True
      TabIndex        =   3
      Text            =   "Combo2"
      Top             =   1560
      Width           =   3495
   End
   Begin VB.Frame Frame1 
      Caption         =   "  CLASE  "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   2772
      Left            =   720
      TabIndex        =   15
      Top             =   2640
      Width           =   4212
      Begin VB.OptionButton Option1 
         Caption         =   "XP = Cta. Cte. Proveedores"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   252
         Left            =   1032
         TabIndex        =   5
         Top             =   360
         Width           =   2412
      End
      Begin VB.OptionButton Option2 
         Caption         =   "XC = Cta. Cte. Clientes"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   252
         Left            =   1032
         TabIndex        =   6
         Top             =   600
         Width           =   2412
      End
      Begin VB.OptionButton Option3 
         Caption         =   "V = Valores Recibidos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   252
         Left            =   1032
         TabIndex        =   7
         Top             =   840
         Width           =   2412
      End
      Begin VB.OptionButton Option4 
         Caption         =   "C = Cheques Emitidos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   252
         Left            =   1032
         TabIndex        =   8
         Top             =   1080
         Width           =   2412
      End
      Begin VB.OptionButton Option5 
         Caption         =   "B = Imputación a Bancos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   252
         Left            =   1032
         TabIndex        =   9
         Top             =   1320
         Width           =   2412
      End
      Begin VB.OptionButton Option6 
         Caption         =   "E = Efectivo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   252
         Left            =   1032
         TabIndex        =   10
         Top             =   1560
         Width           =   2412
      End
      Begin VB.OptionButton Option7 
         Caption         =   "I = Interdepósitos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   252
         Left            =   1032
         TabIndex        =   11
         Top             =   1800
         Width           =   2412
      End
      Begin VB.OptionButton Option8 
         Caption         =   "D = Documentos a Cobrar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   252
         Left            =   1032
         TabIndex        =   12
         Top             =   2040
         Width           =   2412
      End
      Begin VB.OptionButton Option9 
         Caption         =   "O = Obligaciones a Pagar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   252
         Left            =   1032
         TabIndex        =   13
         Top             =   2280
         Width           =   2412
      End
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   1410
      MaxLength       =   50
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   1080
      Width           =   3495
   End
   Begin VB.ComboBox Combo1 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   1410
      Sorted          =   -1  'True
      TabIndex        =   1
      Text            =   "Combo1"
      Top             =   240
      Width           =   3495
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   0
      Top             =   0
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Cta. Cont."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   720
      TabIndex        =   17
      Top             =   2040
      Width           =   705
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Banco"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   720
      TabIndex        =   16
      Top             =   1560
      Width           =   465
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00800000&
      X1              =   4890
      X2              =   690
      Y1              =   840
      Y2              =   840
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Nombre"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   690
      TabIndex        =   14
      Top             =   1080
      Width           =   555
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Código"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   195
      Left            =   690
      TabIndex        =   0
      Top             =   240
      Width           =   495
   End
End
Attribute VB_Name = "Carteras"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Permiso As String
Dim Tabla As Recordset
Dim Edita As Boolean
Dim Bco As Recordset
Dim Cta As Recordset
Private Sub Alta()
    Command3D1.Enabled = True
    Command3D2.Enabled = True
    Command3D3.Enabled = False
    Combo1.Enabled = False
    Combo1.Text = "(nuevo)"
'-----------------------------------------------------
    Text1.SetFocus '<<<
End Sub

Private Sub cmdPrint_Click()
        If InStr(Permiso, "I") = 0 Then
            MsgBox "No tiene autorización para Imprimir", vbCritical
            Exit Sub
        End If
    
    Listado "Carteras", CrystalReport1

End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo1.Text = "" Then
            Alta
            Exit Sub
        End If
        BCombo Me, Combo1, "Carteras", "DESCRIPCION", "CODIGO", 2, "", Tabla
        If Combo1.Tag <> "" Then
            TraigoDatos
            Command3D2.SetFocus
        End If
    End If
End Sub

Private Sub Combo2_GotFocus()
    Foco Combo2
End Sub


Private Sub Combo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo2.Text <> "" Then
            BCombo Me, Combo2, "Bancos", "Descripcion", "Codigo", 2, "", Bco
            If Combo2.Tag <> "" Then Combo3.SetFocus
        End If
    End If
End Sub


Private Sub Combo3_GotFocus()
    Foco Combo3
End Sub


Private Sub Combo3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3.Text <> "" Then
            BCombo Me, Combo3, "Cuentas Contables", "Descripcion", "Codigo", 2, "", Cta
            If Combo3.Tag <> "" Then
                If Command3D1.Enabled = True Then Command3D1.SetFocus
            End If
        End If
    End If
End Sub


Private Sub Command3D1_Click()
    EncontroVal = 0
    ValidoDatos
    If EncontroVal = 0 Then Grabo
End Sub

Private Sub Command3D2_Click()
    Limpio
    Combo1.SetFocus
End Sub

Private Sub Command3D3_Click()
        If InStr(Permiso, "B") = 0 Then
            MsgBox "No tiene autorización para Borrar", vbCritical
            Exit Sub
        End If
    
    
    EncontroVal = 0
    Verifico
    If EncontroVal = 0 Then
        res = MsgBox("¿ Confirma el borrado ?", 36)
        If res = 6 Then
            On Error GoTo ErrorHandlerB
            DBEngine.BeginTrans
            DB.Execute ("Delete * from [CARTERAS] where CODIGO = " & Combo1.Tag)
            DBEngine.CommitTrans
            Command3D2_Click
        Else
            Exit Sub
        End If
    Else
        MsgBox "No puede eliminarse !", 16
    End If
    Exit Sub
    
ErrorHandlerB:
    MsgBox "Operación Anulada", 16
    DBEngine.Rollback
    Command3D2_Click
    Exit Sub
End Sub

Private Sub Form_Activate()
        If InStr(Permiso, "C") = 0 Then
            MsgBox "No tiene autorización para Consultar", vbCritical
            Unload Me
        Else
            Combo1.SetFocus
        End If

End Sub

Private Sub Form_Load()
    Me.Caption = "CARTERAS"
    Set Tabla = DB.OpenRecordset("CARTERAS")  '<<<
    Set Bco = DB.OpenRecordset("BANCOS")
    Set Cta = DB.OpenRecordset("CUENTAS CONTABLES")
    Limpio
    Lleno Bco, Combo2, "Descripcion"
    Lleno Cta, Combo3, "Descripcion"
    Permiso = qPermisos(ByVal gbNivel, "TAB03")
End Sub

Private Sub Grabo()
    If Combo1 = "(nuevo)" Then
        If InStr(Permiso, "A") = 0 Then
            MsgBox "No tiene autorización para dar de Alta", vbCritical
            Exit Sub
        End If
    Else
        If InStr(Permiso, "M") = 0 Then
            MsgBox "No tiene autorización para Modificar", vbCritical
            Exit Sub
        End If
    End If
    
    
    On Error GoTo ErrorHandler
    DBEngine.BeginTrans
    If Combo1.Text = "(nuevo)" Then
        Tabla.AddNew '<<<
    Else
        Tabla.Index = "CODIGO" '<<<
        Tabla.Seek "=", Combo1.Tag '<<<
        If Not Tabla.NoMatch Then Tabla.Edit      '<<<
    End If
    Tabla("DESCRIPCION") = Trim(Text1.Text) '<<<
    Tabla("EDITABLE") = "S"
    Tabla("CTA-CONTABLE") = Combo3.Tag
    Tabla("BANCO") = Combo2.Tag
    If Option1.Value = True Then Tabla("CLASE") = "XP"
    If Option2.Value = True Then Tabla("CLASE") = "XC"
    If Option3.Value = True Then Tabla("CLASE") = "V"
    If Option4.Value = True Then Tabla("CLASE") = "C"
    If Option5.Value = True Then Tabla("CLASE") = "B"
    If Option6.Value = True Then Tabla("CLASE") = "E"
    If Option7.Value = True Then Tabla("CLASE") = "I"
    If Option8.Value = True Then Tabla("CLASE") = "D"
    If Option9.Value = True Then Tabla("CLASE") = "O"
    If Option1.Value = True Or Option2.Value = True Or Option7.Value = True Then
        Tabla("EXIGE-BANCO") = "N"    'XP / XC / I
    Else
        Tabla("EXIGE-BANCO") = "S"
    End If
    Tabla.Update '<<<
    DBEngine.CommitTrans
    Command3D2_Click
    Exit Sub
    
ErrorHandler:
    MsgBox "Operación anulada", 16
    DBEngine.Rollback
    Command3D2_Click
    Exit Sub
End Sub

Private Sub Limpio()
    Combo1.Clear
    Text1.Text = ""
    Command3D1.Enabled = False
    Command3D2.Enabled = False
    Command3D3.Enabled = False
    Combo1.Enabled = True
    Option1.Value = False
    Option2.Value = False
    Option3.Value = False
    Option4.Value = False
    Option5.Value = False
    Option6.Value = False
    Option7.Value = False
    Option8.Value = False
    Option9.Value = False
    Combo2.Text = ""
    Combo2.Tag = ""
    Combo3.Text = ""
    Combo3.Tag = ""
End Sub


Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text1.Text = UCase(Text1.Text)
        If Text1.Text <> "" Then
            Tabla.Index = "DESCRIPCION"       '<<<
            Tabla.Seek "=", Trim(Text1.Text)  '<<<
            If Not Tabla.NoMatch Then
                If Combo1.Text = "(nuevo)" Then
                    MsgBox "Ya existe !", 48 '<<<
                Else
                    If Trim(Tabla("CODIGO")) = Trim(Combo1.Tag) Then
                        Combo2.SetFocus
                    Else
                        MsgBox "Ya existe !", 48 '<<<
                    End If
                End If
            Else
                Combo2.SetFocus
            End If
        End If
    End If
End Sub

Private Sub TraigoDatos()
    Combo1.Enabled = False
'    Command3D1.Enabled = True
    Command3D2.Enabled = True
    'Command3D3.Enabled = True
    '-------------------------------------------------------
    'Traer Campos <<<
    Tabla.Index = "Codigo"
    Tabla.Seek "=", Combo1.Tag
    If Not Tabla.NoMatch Then
        If Tabla("DESCRIPCION") <> "" Then Text1.Text = Tabla("DESCRIPCION")
        Traigo Me, Bco, "Codigo", Tabla("Banco"), "Descripcion", Combo2
        Traigo Me, Cta, "Codigo", Tabla("Cta-Contable"), "Descripcion", Combo3
        Edita = IIf(Tabla("EDITABLE") = "S", True, False)
        Select Case Tabla("CLASE")
            Case "XP"
            Option1.Value = True
            Case "XC"
            Option2.Value = True
            Case "V"
            Option3.Value = True
            Case "C"
            Option4.Value = True
            Case "B"
            Option5.Value = True
            Case "E"
            Option6.Value = True
            Case "I"
            Option7.Value = True
            Case "D"
            Option8.Value = True
            Case "O"
            Option9.Value = True
        End Select
    End If
    If Edita = True Then
        Command3D1.Enabled = True
        Command3D3.Enabled = True
    End If
End Sub

Private Sub ValidoDatos()
    If Text1.Text = "" Then
        EncontroVal = 1
        Text1.SetFocus
        Exit Sub
    Else
        Tabla.Index = "DESCRIPCION"       '<<<
        Tabla.Seek "=", Trim(Text1.Text)  '<<<
        If Not Tabla.NoMatch Then         '<<<
            If Combo1.Text = "(nuevo)" Then
                EncontroVal = 1
                Text1.Text = ""
                Text1.SetFocus
                Exit Sub
            Else
                If Trim(Tabla("CODIGO")) <> Trim(Combo1.Tag) Then '<<<
                    EncontroVal = 1
                    Text1.Text = ""
                    Text1.SetFocus
                    Exit Sub
                End If
            End If
        End If
        
        If Option1.Value = False And Option2.Value = False And Option3.Value = False And Option4.Value = False And Option5.Value = False And Option6.Value = False And Option7.Value = False And Option8.Value = False And Option9.Value = False Then
            EncontroVal = 1
            Exit Sub
        End If
        Valido Me, Bco, "Descripcion", Combo2.Text, "Codigo", Combo2
        If EncontroVal = 1 Then
            Combo2.Text = ""
            Combo2.Tag = ""
            Combo2.SetFocus
            Exit Sub
        End If
        Valido Me, Cta, "Descripcion", Combo3.Text, "Codigo", Combo3
        If EncontroVal = 1 Then
            Combo3.Text = ""
            Combo3.Tag = ""
            Combo3.SetFocus
            Exit Sub
        End If
    End If
End Sub

Private Sub Verifico()

End Sub

