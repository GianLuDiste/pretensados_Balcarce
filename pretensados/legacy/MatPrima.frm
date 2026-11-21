VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form MatPrima 
   Appearance      =   0  'Flat
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   3810
   ClientLeft      =   2130
   ClientTop       =   2055
   ClientWidth     =   5130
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
   HelpContextID   =   240
   Icon            =   "MatPrima.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   3810
   ScaleWidth      =   5130
   StartUpPosition =   2  'CenterScreen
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
      Left            =   3240
      Picture         =   "MatPrima.frx":0A02
      Style           =   1  'Graphical
      TabIndex        =   13
      ToolTipText     =   "Imprimir"
      Top             =   3000
      Width           =   690
   End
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
      Left            =   2520
      Picture         =   "MatPrima.frx":1404
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Borrar"
      Top             =   3000
      Width           =   690
   End
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   1080
      Picture         =   "MatPrima.frx":198E
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Guardar los cambios"
      Top             =   3000
      Width           =   690
   End
   Begin VB.CommandButton Command3D2 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   1800
      Picture         =   "MatPrima.frx":1A0F
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Cancelar las modificaciones"
      Top             =   3000
      Width           =   690
   End
   Begin VB.TextBox Text2 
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
      Height          =   285
      Left            =   1320
      TabIndex        =   3
      Text            =   "Text2"
      Top             =   2160
      Width           =   1212
   End
   Begin VB.TextBox Text3 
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
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   3600
      TabIndex        =   4
      Text            =   "0"
      Top             =   2160
      Width           =   1212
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
      Left            =   1320
      Sorted          =   -1  'True
      TabIndex        =   2
      Text            =   "Combo2"
      Top             =   1680
      Width           =   3495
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
      Left            =   1320
      MaxLength       =   50
      TabIndex        =   1
      Text            =   "Text1"
      Top             =   1200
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
      Left            =   1320
      Sorted          =   -1  'True
      TabIndex        =   0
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
      WindowShowRefreshBtn=   -1  'True
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Unidad"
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
      TabIndex        =   9
      ToolTipText     =   "Unidad de medida"
      Top             =   2160
      Width           =   510
   End
   Begin VB.Label Label5 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Costo"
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
      Left            =   3000
      TabIndex        =   8
      Top             =   2160
      Width           =   405
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo de Mat."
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
      TabIndex        =   7
      Top             =   1680
      Width           =   900
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00800000&
      X1              =   4800
      X2              =   240
      Y1              =   840
      Y2              =   840
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Descripción"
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
      TabIndex        =   6
      Top             =   1200
      Width           =   840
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
      Left            =   600
      TabIndex        =   5
      Top             =   240
      Width           =   495
   End
End
Attribute VB_Name = "MatPrima"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim MatP As Recordset
Dim Tipos As Recordset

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

Private Sub cmdPrint_Click()
    If InStr(Permiso, "I") = 0 Then
        MsgBox "No tiene autorización para Imprimir", vbCritical
        Exit Sub
    End If
    Listado "MatPrima", CrystalReport1

End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo1.Text = "" Then
            Alta
            Exit Sub
        End If
        BCombo Me, Combo1, "Materiales", "DESCRIPCION", "CODIGO", 2, "", MatP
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
        If Combo2 <> "" Then
            BCombo Me, Combo2, "Tipos de Articulo", "DESCRIPCION", "CODIGO", 2, "", Tipos
            If Combo2.Tag <> "" Then Text2.SetFocus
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
        MsgBox "No tiene autorización para dar de Baja", vbCritical
        Exit Sub
    End If
    
    EncontroVal = 0
    Verifico
    If EncontroVal = 0 Then
        res = MsgBox("¿ Confirma el borrado ?", 36)
        If res = 6 Then
            On Error GoTo ErrorHandlerB
            DBEngine.BeginTrans
            DB.Execute ("Delete * from MATERIALES where CODIGO = " & Combo1.Tag)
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

Private Sub TraigoDatos()
    Combo1.Enabled = False
    Command3D1.Enabled = True
    Command3D2.Enabled = True
    Command3D3.Enabled = True
    '-------------------------------------------------------
    'Campos <<<
    MatP.Index = "Codigo"
    MatP.Seek "=", Combo1.Tag
    If Not MatP.NoMatch Then
        If MatP("Descripcion") <> "" Then Text1.Text = MatP("Descripcion")
        Traigo Me, Tipos, "Codigo", MatP("Tipo"), "Descripcion", Combo2
        If MatP("IdUnidad") <> "" Then Text2.Text = MatP("IdUnidad")
        If MatP("Pcio_Costo") <> "" Then Text3.Text = MatP("Pcio_Costo")
    End If
End Sub


Private Sub Form_Load()
    Me.Caption = "MATERIAS PRIMAS"
    Set MatP = DB.OpenRecordset("MATERIALES")  '<<<
    Set Tipos = DB.OpenRecordset("TIPOS DE MATERIAL")
    Limpio
    Lleno Tipos, Combo2, "Descripcion"
    Permiso = qPermisos(ByVal gbNivel, "MAT02")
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
        MatP.AddNew '<<<
    Else
        MatP.Index = "CODIGO" '<<<
        MatP.Seek "=", Combo1.Tag '<<<
        If Not MatP.NoMatch Then MatP.Edit      '<<<
    End If
    MatP("DESCRIPCION") = Trim(Text1.Text) '<<<
    MatP("IdUNIDAD") = Trim(Text2.Text) '<<<
    If IsNumeric(Text3.Text) Then MatP("COSTO") = CDbl(Text3.Text)  '<<<
    MatP("TIPO") = Trim(Combo2.Tag) '<<<
    MatP.Update '<<<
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
    Text2.Text = ""
    Text3.Text = ""
    Combo2.Text = ""
    Combo2.Tag = ""
    Command3D1.Enabled = False
    Command3D2.Enabled = False
    Command3D3.Enabled = False
    Combo1.Enabled = True
End Sub


Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text1.Text = UCase(Text1.Text)
        If Text1.Text <> "" Then
            MatP.Index = "DESCRIPCION"       '<<<
            MatP.Seek "=", Trim(Text1.Text)  '<<<
            If Not MatP.NoMatch Then
                If Combo1.Text = "(nuevo)" Then
                    MsgBox "Ya existe !", 48 '<<<
                Else
                    If Trim(MatP("CODIGO")) = Trim(Combo1.Tag) Then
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

Private Sub ValidoDatos()
    If Text1.Text = "" Then
        EncontroVal = 1
        Text1.SetFocus
        Exit Sub
    Else
        MatP.Index = "DESCRIPCION"       '<<<
        MatP.Seek "=", Trim(Text1.Text)  '<<<
        If Not MatP.NoMatch Then         '<<<
            If Combo1.Text = "(nuevo)" Then
                EncontroVal = 1
                Text1.Text = ""
                Text1.SetFocus
                Exit Sub
            Else
                If Trim(MatP("CODIGO")) <> Trim(Combo1.Tag) Then '<<<
                    EncontroVal = 1
                    Text1.Text = ""
                    Text1.SetFocus
                    Exit Sub
                End If
            End If
        Else
            Valido Me, Tipos, "Descripcion", Combo2.Text, "Codigo", Combo2
            If EncontroVal = 1 Then
                Combo2.Text = ""
                Combo2.Tag = ""
                Combo2.SetFocus
                Exit Sub
            End If
        End If
    End If
End Sub

Private Sub Verifico()

End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text3.SetFocus
    End If
End Sub


Private Sub Text3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Not IsNumeric(Text3) Then
            Text3 = ""
        Else
            If Command3D1.Enabled = True Then Command3D1.SetFocus
        End If
    End If
End Sub


