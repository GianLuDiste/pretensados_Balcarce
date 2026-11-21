VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form Articulos 
   Appearance      =   0  'Flat
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   4380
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
   Icon            =   "Articulos.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4380
   ScaleWidth      =   5130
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
      Left            =   2640
      Picture         =   "Articulos.frx":0A02
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Borrar"
      Top             =   3480
      Width           =   735
   End
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   1200
      Picture         =   "Articulos.frx":0F8C
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Guardar los cambios"
      Top             =   3480
      Width           =   690
   End
   Begin VB.CommandButton Command3D2 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   1920
      Picture         =   "Articulos.frx":100D
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Cancelar las modificaciones"
      Top             =   3480
      Width           =   690
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   1800
      Top             =   1800
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
   End
   Begin VB.TextBox Text3 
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
      TabIndex        =   4
      Text            =   "0"
      Top             =   2640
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
      TabIndex        =   3
      Text            =   "Combo2"
      Top             =   2160
      Width           =   3495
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
      Height          =   285
      Left            =   1320
      MaxLength       =   50
      TabIndex        =   2
      Text            =   "Text2"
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
      Left            =   3360
      Picture         =   "Articulos.frx":1317
      Style           =   1  'Graphical
      TabIndex        =   13
      ToolTipText     =   "Imprimir"
      Top             =   3480
      Width           =   735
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
      Left            =   240
      TabIndex        =   9
      Top             =   2640
      Width           =   405
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo de Artíc."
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
      TabIndex        =   8
      Top             =   2160
      Width           =   975
   End
   Begin VB.Label Label3 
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
      TabIndex        =   7
      Top             =   1680
      Width           =   840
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
      Caption         =   "Identificación"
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
      Width           =   945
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
Attribute VB_Name = "Articulos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Artic As Recordset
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
    
    Listado "Articulos", CrystalReport1

End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo1.Text = "" Then
            Alta
            Exit Sub
        End If
        BCombo Me, Combo1, "Articulos", "IDENTIFICACION", "CODIGO", 2, "", Artic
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
            If Combo2.Tag <> "" Then Text3.SetFocus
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
            DB.Execute ("Delete * from ARTICULOS where CODIGO = " & Combo1.Tag)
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
    Artic.Index = "Codigo"
    Artic.Seek "=", Combo1.Tag
    If Not Artic.NoMatch Then
        If Artic("Identificacion") <> "" Then Text1.Text = Artic("Identificacion")
        If Artic("Descripcion") <> "" Then Text2.Text = Artic("Descripcion")
        Traigo Me, Tipos, "Codigo", Artic("Tipo"), "Descripcion", Combo2
        If Artic("Costo") <> "" Then Text3.Text = Artic("Costo")
    End If
End Sub


Private Sub Form_Load()
    Me.Caption = "ARTICULOS"
    Set Artic = DB.OpenRecordset("ARTICULOS")  '<<<
    Set Tipos = DB.OpenRecordset("TIPOS DE ARTICULO")
    Limpio
    Lleno Tipos, Combo2, "Descripcion"
    Permiso = qPermisos(ByVal gbNivel, "PRO02")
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
        Artic.AddNew '<<<
    Else
        Artic.Index = "CODIGO" '<<<
        Artic.Seek "=", Combo1.Tag '<<<
        If Not Artic.NoMatch Then Artic.Edit      '<<<
    End If
    Artic("IDENTIFICACION") = Trim(Text1.Text) '<<<
    Artic("DESCRIPCION") = Trim(Text2.Text) '<<<
    If IsNumeric(Text3) Then Artic("COSTO") = Trim(Text3.Text) '<<<
    Artic("TIPO") = Trim(Combo2.Tag) '<<<
    Artic("LISTA-ACT") = gListaC
    Artic.Update '<<<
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
            Artic.Index = "IDENTIFICACION"       '<<<
            Artic.Seek "=", Trim(Text1.Text)  '<<<
            If Not Artic.NoMatch Then
                If Combo1.Text = "(nuevo)" Then
                    MsgBox "Ya existe !", 48 '<<<
                Else
                    If Trim(Artic("CODIGO")) = Trim(Combo1.Tag) Then
                        Text2.SetFocus
                    Else
                        MsgBox "Ya existe !", 48 '<<<
                    End If
                End If
            Else
                Text2.SetFocus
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
        Artic.Index = "IDENTIFICACION"       '<<<
        Artic.Seek "=", Trim(Text1.Text)  '<<<
        If Not Artic.NoMatch Then         '<<<
            If Combo1.Text = "(nuevo)" Then
                EncontroVal = 1
                Text1.Text = ""
                Text1.SetFocus
                Exit Sub
            Else
                If Trim(Artic("CODIGO")) <> Trim(Combo1.Tag) Then '<<<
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
        Combo2.SetFocus
    End If
End Sub


Private Sub Text3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Not IsNumeric(Text3) Then
            Text3 = ""
        Else
            Text3.Text = ADecimal(gbSepDec, Text3.Text)
            If Command3D1.Enabled = True Then Command3D1.SetFocus
        End If
    End If
End Sub


