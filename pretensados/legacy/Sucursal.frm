VERSION 5.00
Begin VB.Form Sucursales 
   Appearance      =   0  'Flat
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4320
   ClientLeft      =   2130
   ClientTop       =   2055
   ClientWidth     =   4755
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
   Icon            =   "Sucursal.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4320
   ScaleWidth      =   4755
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
      Left            =   2752
      Picture         =   "Sucursal.frx":0A02
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Borrar"
      Top             =   3480
      Width           =   690
   End
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   1312
      Picture         =   "Sucursal.frx":0F8C
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Guardar los cambios"
      Top             =   3480
      Width           =   690
   End
   Begin VB.CommandButton Command3D2 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   2032
      Picture         =   "Sucursal.frx":100D
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Cancelar las modificaciones"
      Top             =   3480
      Width           =   690
   End
   Begin VB.TextBox IntText1 
      Alignment       =   2  'Center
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
      Left            =   3000
      TabIndex        =   6
      Text            =   "0"
      Top             =   1800
      Width           =   855
   End
   Begin VB.TextBox IntText2 
      Alignment       =   2  'Center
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
      Left            =   3000
      TabIndex        =   5
      Text            =   "0"
      Top             =   2280
      Width           =   855
   End
   Begin VB.TextBox IntText3 
      Alignment       =   2  'Center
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
      Left            =   3000
      TabIndex        =   4
      Text            =   "0"
      Top             =   2760
      Width           =   855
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
      Left            =   960
      MaxLength       =   50
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   1080
      Width           =   735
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
      Left            =   960
      Sorted          =   -1  'True
      TabIndex        =   1
      Text            =   "Combo1"
      Top             =   240
      Width           =   3495
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Próximo Número Factura  A"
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
      Left            =   960
      TabIndex        =   9
      Top             =   1800
      Width           =   2145
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Próximo Número Factura  B"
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
      Left            =   960
      TabIndex        =   8
      Top             =   2280
      Width           =   2025
   End
   Begin VB.Label Label5 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Próximo Número Factura  X"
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
      Left            =   960
      TabIndex        =   7
      Top             =   2760
      Width           =   1935
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00800000&
      X1              =   4440
      X2              =   240
      Y1              =   840
      Y2              =   840
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Sucursal"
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
      Left            =   240
      TabIndex        =   3
      Top             =   1080
      Width           =   615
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
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   495
   End
End
Attribute VB_Name = "Sucursales"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Tabla As Recordset
Dim Permiso As String

Private Sub Alta()
    Command3D1.Enabled = True
    Command3D2.Enabled = True
    Command3D3.Enabled = False
    Combo1.Enabled = False
    Combo1.Text = "(nuevo)"
'-----------------------------------------------------
    Text1.SetFocus '<<<
End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo1.Text = "" Then
            Alta
            Exit Sub
        End If
        BCombo Me, Combo1, "Sucursales", "DESCRIPCION", "CODIGO", 2, "", Tabla
        If Combo1.Tag <> "" Then
            TraigoDatos
            Command3D2.SetFocus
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
            DB.Execute ("Delete * from SUCURSALES where CODIGO = " & Combo1.Tag)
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
    Me.Caption = "SUCURSALES"
    Set Tabla = DB.OpenRecordset("SUCURSALES")  '<<<
    Limpio
    Permiso = qPermisos(ByVal gbNivel, "TAB01")
End Sub

Private Sub Grabo()
    On Error GoTo ErrorHandler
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
    
    DBEngine.BeginTrans
    If Combo1.Text = "(nuevo)" Then
        Tabla.AddNew '<<<
    Else
        Tabla.Index = "CODIGO" '<<<
        Tabla.Seek "=", Combo1.Tag '<<<
        If Not Tabla.NoMatch Then Tabla.Edit      '<<<
    End If
    Tabla("DESCRIPCION") = Trim(Text1.Text) '<<<
    Tabla("FacA") = IntText1
    Tabla("FacB") = IntText2
    Tabla("FacX") = IntText3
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
    IntText1 = 0
    IntText2 = 0
    IntText3 = 0
    Command3D1.Enabled = False
    Command3D2.Enabled = False
    Command3D3.Enabled = False
    Combo1.Enabled = True
End Sub

Private Sub IntText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(IntText1) Then
            IntText1 = Format(IntText1, "00000000")
            If Val(IntText1) > 0 Then IntText2.SetFocus
        Else
            IntText1 = 0
        End If
    End If
End Sub


Private Sub IntText2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(IntText2) Then
            IntText2 = Format(IntText2, "00000000")
            If Val(IntText2) > 0 Then IntText3.SetFocus
        Else
            IntText2 = 0
        End If
    End If
End Sub


Private Sub IntText3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(IntText3) Then
            IntText3 = Format(IntText3, "00000000")
            If Val(IntText3) > 0 Then
                If Command3D1.Enabled = True Then Command3D1.SetFocus
            End If
        Else
            IntText3 = 0
        End If
    End If
End Sub


Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Not IsNumeric(Text1) Then
            Text1 = ""
            Exit Sub
        Else
            Text1 = Format(Text1, "0000")
            Tabla.Index = "DESCRIPCION"       '<<<
            Tabla.Seek "=", Trim(Text1.Text)  '<<<
            If Not Tabla.NoMatch Then
                If Combo1.Text = "(nuevo)" Then
                    MsgBox "Ya existe !", 48 '<<<
                Else
                    If Trim(Tabla("CODIGO")) = Trim(Combo1.Tag) Then
                        IntText1.SetFocus
                    Else
                        MsgBox "Ya existe !", 48 '<<<
                    End If
                End If
            Else
                IntText1.SetFocus
            End If
        End If
    End If
End Sub

Private Sub TraigoDatos()
    Combo1.Enabled = False
    Command3D1.Enabled = True
    Command3D2.Enabled = True
    Command3D3.Enabled = True
    '-------------------------------------------------------
    'Traer Campos <<<
    Tabla.Index = "Codigo"
    Tabla.Seek "=", Combo1.Tag
    If Not Tabla.NoMatch Then
        If Tabla("DESCRIPCION") <> "" Then Text1.Text = Tabla("DESCRIPCION")
        If Tabla("FacA") <> "" Then IntText1.Text = Format(Tabla("FacA"), "00000000")
        If Tabla("FacB") <> "" Then IntText2.Text = Format(Tabla("FacB"), "00000000")
        If Tabla("FacX") <> "" Then IntText3.Text = Format(Tabla("FacX"), "00000000")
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
        If Not IsNumeric(IntText1) Then
            EncontroVal = 1
            IntText1.SetFocus
            Exit Sub
        End If
        If Not IsNumeric(IntText2) Then
            EncontroVal = 1
            IntText2.SetFocus
            Exit Sub
        End If
        If Not IsNumeric(IntText3) Then
            EncontroVal = 1
            IntText3.SetFocus
            Exit Sub
        End If
    End If
End Sub

Private Sub Verifico()

End Sub

