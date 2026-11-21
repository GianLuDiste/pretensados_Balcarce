VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form NCP 
   Appearance      =   0  'Flat
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Notas de Crédito de Proveedores"
   ClientHeight    =   4545
   ClientLeft      =   615
   ClientTop       =   1215
   ClientWidth     =   7320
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
   Icon            =   "NCP.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4545
   ScaleWidth      =   7320
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox Text16 
      Alignment       =   1  'Right Justify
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
      Left            =   2715
      MaxLength       =   50
      TabIndex        =   11
      Text            =   "0.00"
      Top             =   3360
      Width           =   1215
   End
   Begin VB.TextBox Text11 
      Alignment       =   1  'Right Justify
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
      Left            =   2715
      MaxLength       =   50
      TabIndex        =   10
      Text            =   "0.00"
      Top             =   3000
      Width           =   1215
   End
   Begin VB.CheckBox Check3 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Movimiento Interno"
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
      Height          =   255
      Left            =   5160
      TabIndex        =   27
      Top             =   840
      Width           =   2175
   End
   Begin VB.CommandButton Command1 
      Appearance      =   0  'Flat
      Height          =   510
      Left            =   5640
      Picture         =   "NCP.frx":058A
      Style           =   1  'Graphical
      TabIndex        =   26
      ToolTipText     =   "Buscar"
      Top             =   2640
      Width           =   735
   End
   Begin VB.CommandButton Command2 
      Appearance      =   0  'Flat
      Height          =   510
      Left            =   5640
      Picture         =   "NCP.frx":0B14
      Style           =   1  'Graphical
      TabIndex        =   25
      ToolTipText     =   "Borrar"
      Top             =   3240
      Width           =   735
   End
   Begin VB.TextBox Text12 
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
      Left            =   5640
      MaxLength       =   8
      TabIndex        =   6
      Text            =   "Text12"
      ToolTipText     =   "Nro. impreso de la factura"
      Top             =   1560
      Width           =   1225
   End
   Begin VB.TextBox Text6 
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
      Left            =   4200
      MaxLength       =   4
      TabIndex        =   5
      Text            =   "Tex6"
      ToolTipText     =   "Nro. impreso de la factura"
      Top             =   1560
      Width           =   615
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
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   3000
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   1560
      Width           =   615
   End
   Begin VB.TextBox Text3 
      Alignment       =   1  'Right Justify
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
      Left            =   2715
      TabIndex        =   9
      Text            =   "0.00"
      Top             =   2640
      Width           =   1215
   End
   Begin VB.TextBox Text2 
      Alignment       =   1  'Right Justify
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   2715
      TabIndex        =   7
      Text            =   "0.00"
      Top             =   2280
      Width           =   1215
   End
   Begin VB.TextBox Text4 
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
      Left            =   1440
      Locked          =   -1  'True
      TabIndex        =   1
      Text            =   "Text4"
      Top             =   840
      Width           =   3375
   End
   Begin VB.TextBox Text5 
      Alignment       =   1  'Right Justify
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
      Left            =   1995
      TabIndex        =   8
      Text            =   "0.00"
      Top             =   2640
      Width           =   615
   End
   Begin VB.TextBox Text7 
      Alignment       =   1  'Right Justify
      ForeColor       =   &H00008000&
      Height          =   285
      Left            =   2715
      TabIndex        =   12
      Text            =   "0.00"
      Top             =   3720
      Width           =   1215
   End
   Begin VB.CommandButton Command3D2 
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
      Height          =   510
      Left            =   4395
      Picture         =   "NCP.frx":109E
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   3240
      Width           =   1170
   End
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Caption         =   "&Grabar NC"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   510
      Left            =   4395
      Picture         =   "NCP.frx":1AA0
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   2640
      Width           =   1170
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
      Left            =   1440
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   1200
      Width           =   5415
   End
   Begin VB.ComboBox Combo1 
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
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   1440
      Sorted          =   -1  'True
      TabIndex        =   0
      Text            =   "Combo1"
      Top             =   480
      Width           =   5415
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   1440
      TabIndex        =   3
      ToolTipText     =   "Fecha de la factura"
      Top             =   1560
      Width           =   1005
      _ExtentX        =   1773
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
   Begin VB.Label Label18 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Percepción IIBB"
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
      Left            =   1440
      TabIndex        =   29
      Top             =   3045
      Width           =   1155
   End
   Begin VB.Label Label20 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Percepción IVA"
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
      Left            =   1440
      TabIndex        =   28
      Top             =   3360
      Width           =   1110
   End
   Begin VB.Label Label19 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Número"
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
      Left            =   5040
      TabIndex        =   24
      Top             =   1560
      Width           =   555
   End
   Begin VB.Label Label21 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Suc."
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
      Left            =   3840
      TabIndex        =   23
      Top             =   1560
      Width           =   330
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo"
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
      Left            =   2640
      TabIndex        =   22
      Top             =   1560
      Width           =   315
   End
   Begin VB.Label Label6 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Importe $"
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
      Left            =   1395
      TabIndex        =   21
      Top             =   2280
      Width           =   660
   End
   Begin VB.Label Label8 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Cond. IVA"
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
      Left            =   480
      TabIndex        =   20
      Top             =   840
      Width           =   720
   End
   Begin VB.Label Label10 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "% IVA"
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
      Left            =   1395
      TabIndex        =   19
      Top             =   2640
      Width           =   420
   End
   Begin VB.Label Label11 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Total $"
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
      Left            =   1395
      TabIndex        =   18
      Top             =   3720
      Width           =   495
   End
   Begin VB.Label Label12 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha"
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
      Left            =   480
      TabIndex        =   16
      Top             =   1560
      Width           =   450
   End
   Begin VB.Label Label9 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Detalle NC"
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
      Left            =   480
      TabIndex        =   17
      Top             =   1200
      Width           =   780
   End
   Begin VB.Label Label15 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Proveedor"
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
      Left            =   480
      TabIndex        =   15
      Top             =   480
      Width           =   735
   End
End
Attribute VB_Name = "NCP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Prov As Recordset
Dim TIva As Recordset
Dim Fact As Recordset
Dim ContDeudas As Recordset
Dim Cta As Recordset

Dim Qry As QueryDef
Dim Snp As Recordset
Dim Mal As String

Dim Permiso As String
Private Sub Alta()
    Command3D1.Enabled = True
    Command3D2.Enabled = True
    Combo1.Enabled = False
    Combo1.Text = "(nuevo)"
    '-----------------------------------------------------
    Text1.SetFocus '<<<
End Sub

Private Sub Combo1_GotFocus()
    Foco Combo1
End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo1, "Proveedores", "Razon-Social", "Codigo", 2, "", Prov
        If Combo1.Tag <> "" Then
            Traigo Me, TIva, "Codigo", Prov("Iva"), "Descripcion", Text4
            Text1.SetFocus
        End If
    End If
End Sub



Private Sub Combo3_GotFocus()
    Foco Combo3
End Sub


Private Sub Combo3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3.ListIndex >= 0 Then
            Combo3.Tag = Combo3.Text
            If Combo3.Text = "A" Then
                Text5 = Format(21, "Fixed")
            Else
                Text5 = Format(0, "Fixed")
            End If
            Text6.SetFocus
        Else
            Combo3.Tag = ""
        End If
    End If
End Sub


Private Sub Command1_Click()
    gOC = 0
    BusqxNroP.Text1 = "NCP"
    BusqxNroP.Show 1
    If gOC > 0 Then TraigoxNI
    Command3D2.SetFocus
End Sub

Private Sub Command2_Click()
    If InStr(Permiso, "B") = 0 Then
        MsgBox "No tiene autorización para Borrar", vbCritical
        Exit Sub
    End If
    
    NI = InputBox("Ingrese el Nro. Interno de la NC a borrar")
    If IsNumeric(NI) Then
        gOC = Val(NI)
        TraigoxNI
        If Mal = "no" Then
            'Si no es NC
            If Fact("Doc") <> "NCP" Then
                MsgBox "El número no corresponde a una NC !", vbExclamation
                Command3D2_Click
                Exit Sub
            End If
            'Si tiene algún pago no la puede borrar
            Cta.Index = "Deuda+Doc"
            Cta.Seek "=", gOC, "NCP"
            If Not Cta.NoMatch Then
                If Cta("Saldo") <> Cta("Importe") Then
                    MsgBox "NC ya aplicada. No puede borrarse", vbCritical
                    Command3D2_Click
                    Exit Sub
                End If
            End If
            res = MsgBox("¿ Confirma borrar la NC " & NI & " ?", 36)
            If res = 6 Then
                'Borro Cabecera y Cta.Cte.
                DB.Execute "Delete * from [FACTURAS PRV] where [NRO-INT] = " & NI
                DB.Execute "Delete * from [CTA CTE PRV] where DOC = 'NCP' and [NRO-DEUDA] = " & NI
            End If
        End If
    End If
    Command3D2_Click
End Sub


Private Sub Command3D1_Click()
    If InStr(Permiso, "A") = 0 Then
        MsgBox "No tiene autorización para dar de Alta", vbCritical
        Exit Sub
    End If
    
    EncontroVal = 0
    ValidoDatos
    If EncontroVal = 0 Then
        MandoNC
        Command3D2_Click
    End If
End Sub

Private Sub Command3D2_Click()
    Limpio
    Combo1.SetFocus
End Sub

Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateText1) Then
            Combo3.SetFocus
        Else
            BorroFechaL DateText1
        End If
    End If
End Sub


Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Consultar", vbCritical
        Unload Me
    End If
'    Combo1.SetFocus
End Sub


Private Sub TraigoxNI()
    Mal = "no"
    Command3D1.Enabled = False
    '-------------------------
    Fact.Index = "Nro-Int"
    Fact.Seek "=", gOC
    If Fact.NoMatch Then
        Mal = "si"
        MsgBox "NC inexistente!", vbExclamation
    Else
        Traigo Me, Prov, "Codigo", Fact("Proveedor"), "Razon-Social", Combo1
        Traigo Me, TIva, "Codigo", Prov("Iva"), "Descripcion", Text4
        If IsDate(Fact("Fecha")) Then DateText1 = Format(Fact("Fecha"), "dd/mm/yyyy")
        Select Case Fact("Letra")
            Case "A"
                Combo3.ListIndex = 0
            Case "B"
                Combo3.ListIndex = 1
            Case "C"
                Combo3.ListIndex = 2
            Combo3.Tag = Combo3.Text
        End Select
        If Fact("Sucursal") <> "" Then Text6.Text = Format(Fact("Sucursal"), "0000")
        If Fact("Nro-Fac") <> "" Then Text12.Text = Format$(Fact("Nro-Fac"), "00000000")
        If Fact("Importe-Total") <> "" Then Text2.Text = ADecimal(gbSepDec, Fact("Importe-Total"))
        If Fact("Porc-Iva") <> "" Then Text5.Text = ADecimal(gbSepDec, Fact("Porc-Iva"))
        If Fact("Importe-Iva") <> "" Then Text3.Text = ADecimal(gbSepDec, Fact("Importe-Iva"))
        If Fact("Importe-Neto") <> "" Then Text7.Text = ADecimal(gbSepDec, Fact("Importe-Neto"))
        If Fact("Detalle") <> "" Then Text1 = Fact("Detalle")
        If Fact("Mov_Int") = "S" Then Check3.Value = 1
   End If
End Sub


Private Sub Form_Load()
    Set ContDeudas = DB.OpenRecordset("CONTADOR FACT PRV")
    Set Prov = DB.OpenRecordset("PROVEEDORES")
    Set TIva = DB.OpenRecordset("IVA")
    Set Fact = DB.OpenRecordset("FACTURAS PRV")
    Set Cta = DB.OpenRecordset("CTA CTE PRV")
    Limpio
    Combo3.AddItem "A": Combo3.AddItem "B": Combo3.AddItem "C"
    
    Permiso = qPermisos(ByVal gbNivel, "PRV04")
End Sub

Private Sub Limpio()
    Combo1.Clear: Combo1.Text = "": Combo1.Tag = ""
    Combo3.ListIndex = -1: Combo3.Tag = ""
    Text1.Text = ""
    DateText1 = Format(Date, "dd/mm/yyyy")
    Text4.Text = ""
    Text5.Text = Format(0, "Fixed")
    Text6.Text = ""
    Text2.Text = Format(0, "Fixed")
    Text3.Text = Format(0, "Fixed")
    Text7.Text = Format(0, "Fixed")
    Text11.Text = Format(0, "Fixed")
    Text16.Text = Format(0, "Fixed")
    Text12.Text = ""
    Check3.Value = 0
    Command3D1.Enabled = True
    Command2.Enabled = True
End Sub

Private Sub MandoNC()
    DBEngine.BeginTrans
    Prove = Combo1.Tag
    'Nuevo #Deuda
    ContDeudas.MoveFirst
    ProxDeu = ContDeudas("Ultimo") + 1
    ContDeudas.Edit
    ContDeudas("Ultimo") = ProxDeu
    ContDeudas.Update
    'Cabecera <<< ------------------------------
    Fact.AddNew
    Fact("Nro-Int") = ProxDeu
    Fact("Proveedor") = Prove
    If IsDate(DateText1) Then
        Fact("Fecha") = DateText1
    Else
        Fact("Fecha") = Null
    End If
    Fact("Letra") = Combo3.Text
    Fact("Sucursal") = Text6
    Fact("Nro-Fac") = Text12
    If IsDate(DateText1) Then
        Fact("Fecha-Vto") = DateText1
    Else
        Fact("Fecha-Vto") = Null
    End If
    Fact("Detalle") = Text1
    Fact("Importe-Total") = CDbl(Text2)
    Fact("Porc-Iva") = CDbl(Text5)
    Fact("Importe-Iva") = CDbl(Text3)
    'Nuevo-
    Fact("Percep_IIBB") = CDbl(Text11.Text)
    Fact("Percep_IVA") = CDbl(Text16.Text)
    '------
    Fact("Importe-Neto") = CDbl(Text7)
    Fact("Doc") = "NCP"
    Fact("Mov_Int") = IIf(Check3.Value = 0, "N", "S")
    Fact.Update  '<<<
    'Cta. Cte. <<< -----------------------------
    Cta.AddNew
    Cta("Nro-Deuda") = ProxDeu
    Cta("Proveedor") = Prove
    If IsDate(DateText1) Then
        Cta("Fecha") = DateText1
    Else
        Cta("Fecha") = Null
    End If
    Cta("Nro-Pago") = 0
    Cta("Debitos") = CDbl(Text7)
    Cta("Creditos") = 0
    Cta("Importe") = CDbl(Text7) * (-1)      '?
    Cta("Saldo") = CDbl(Text7) * (-1)        '?
    Cta("Doc") = "NCP"
    Cta("Mov_Int") = IIf(Check3.Value = 0, "N", "S")
    Cta.Update
    '-------------------------------------------
    DBEngine.CommitTrans
    MsgBox "NC Nº: " & ProxDeu, 64
    Command3D2_Click
    Exit Sub

ErrorHandler:
    MsgBox "Operación Anulada", 16
    DBEngine.Rollback
    Command3D2_Click
    Exit Sub
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text1 <> "" Then DateText1.SetFocus
    End If
End Sub

Private Sub ValidoDatos()
    Valido Me, Prov, "Razon-Social", Combo1.Text, "Codigo", Combo1
    If EncontroVal = 1 Then
        Combo1.Text = ""
        Combo1.SetFocus
        Exit Sub
    End If
    If Text1.Text = "" Then
        EncontroVal = 1
        Text1.SetFocus
        Exit Sub
    End If
    If Not IsDate(DateText1) Then
        EncontroVal = 1
        BorroFechaL DateText1
        DateText1.SetFocus
        Exit Sub
    End If
    If IsNumeric(Text2) Then
        If CDbl(Text2) = 0 Then
            EncontroVal = 1
            Text2.SetFocus
            Exit Sub
        End If
    Else
        EncontroVal = 1
        Text2 = ""
        Text2.SetFocus
        Exit Sub
    End If
    If IsNumeric(Text5.Text) Then
      '  t = CDbl(Text2.Text) * CDbl(Text5.Text) / 100
      '  Text3.Text = ADecimal(gbSepDec, t)
      '  Text7.Text = ADecimal(gbSepDec, t + CDbl(Text2.Text))
    Else
        EncontroVal = 1
        Text5 = ""
        Text5.SetFocus
        Exit Sub
    End If
    If Combo3.ListIndex = -1 Then
        EncontroVal = 1
        Combo3.SetFocus
        Exit Sub
    End If
End Sub

Private Sub Verifico()

End Sub





Private Sub Text11_GotFocus()
    Text11.SelStart = 0
    Text11.SelLength = Len(Text11.Text)
End Sub

Private Sub Text11_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text11.Text) Then
            Text5.Text = ADecimal(gbSepDec, Text5.Text)
            '------------------------------
            t = CDbl(Text2.Text) * CDbl(Text5.Text) / 100
            Text3.Text = ADecimal(gbSepDec, t)
            Text7.Text = ADecimal(gbSepDec, t + CDbl(Text2.Text))
            
            If IsNumeric(Text11.Text) Then Text7.Text = Text7.Text + CDbl(Text11.Text)
            If IsNumeric(Text16.Text) Then Text7.Text = Text7.Text + CDbl(Text16.Text)

            '------------------------------
            Text16.SetFocus
        Else
            Text11.Text = Format(0, "Fixed")
        End If
    End If
End Sub


Private Sub Text12_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text12) Then
            Text12 = Format(Text12, "00000000")
            'Miro si existe
            Fact.Index = "Doc+Nro-Fac"
            Fact.Seek "=", "NCP", Combo1.Tag, Combo3.Text, Text6, Text12
            If Fact.NoMatch Then
                Text2.SetFocus
            Else
                MsgBox "Ya existe!", vbCritical
                Text12 = ""
            End If
        Else
            Text12 = ""
        End If
    End If
End Sub


Private Sub Text16_GotFocus()
    Text16.SelStart = 0
    Text16.SelLength = Len(Text16.Text)
End Sub

Private Sub Text16_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text16.Text) Then
            Text5.Text = ADecimal(gbSepDec, Text5.Text)
            '------------------------------
            t = CDbl(Text2.Text) * CDbl(Text5.Text) / 100
            Text3.Text = ADecimal(gbSepDec, t)
            Text7.Text = ADecimal(gbSepDec, t + CDbl(Text2.Text))
            
            If IsNumeric(Text11.Text) Then Text7.Text = Text7.Text + CDbl(Text11.Text)
            If IsNumeric(Text16.Text) Then Text7.Text = Text7.Text + CDbl(Text16.Text)

            '------------------------------
            Command3D1.SetFocus
        Else
            Text16.Text = Format(0, "Fixed")
        End If
    End If

End Sub


Private Sub Text2_GotFocus()
    Text2.SelStart = 0
    Text2.SelLength = Len(Text2.Text)
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text2) Then
            If CDbl(Text2.Text) > 0 Then
                Text2.Text = ADecimal(gbSepDec, Text2.Text)
                '------------------------------
                t = CDbl(Text2.Text) * CDbl(Text5.Text) / 100
                Text3.Text = ADecimal(gbSepDec, t)
                Text7.Text = ADecimal(gbSepDec, t + CDbl(Text2.Text))
                
                If IsNumeric(Text11.Text) Then Text7.Text = Text7.Text + CDbl(Text11.Text)
                If IsNumeric(Text16.Text) Then Text7.Text = Text7.Text + CDbl(Text16.Text)
                                
                '------------------------------
                Text5.SetFocus
            Else
                Text2.Text = Format(0, "Fixed")
                Text3.Text = Format(0, "Fixed")
            End If
        Else
            Text2 = Format(0, "Fixed")
        End If
    End If
End Sub




Private Sub Text3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text3) Then
            Text3.Text = ADecimal(gbSepDec, Text3.Text)
            
            Text7.Text = ADecimal(gbSepDec, CDbl(Text3.Text) + CDbl(Text2.Text))
            
            If IsNumeric(Text11.Text) Then Text7.Text = Text7.Text + CDbl(Text11.Text)
            If IsNumeric(Text16.Text) Then Text7.Text = Text7.Text + CDbl(Text16.Text)

            '------------------------------
            Command3D1.SetFocus
        Else
            Text5 = Format(0, "Fixed")
        End If
    End If
End Sub

Private Sub Text5_GotFocus()
    Text5.SelStart = 0
    Text5.SelLength = Len(Text5.Text)
End Sub

Private Sub Text5_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text5) Then
            Text5.Text = ADecimal(gbSepDec, Text5.Text)
            '------------------------------
            t = CDbl(Text2.Text) * CDbl(Text5.Text) / 100
            Text3.Text = ADecimal(gbSepDec, t)
            Text7.Text = ADecimal(gbSepDec, t + CDbl(Text2.Text))
            
            If IsNumeric(Text11.Text) Then Text7.Text = Text7.Text + CDbl(Text11.Text)
            If IsNumeric(Text16.Text) Then Text7.Text = Text7.Text + CDbl(Text16.Text)

            '------------------------------
            Command3D1.SetFocus
        Else
            Text5 = Format(0, "Fixed")
        End If
    End If
End Sub


Private Sub Text6_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text6) Then
            Text6.Text = Format(Text6, "0000")
            Text12.SetFocus
        Else
            Text6 = ""
        End If
    End If
End Sub





Private Sub Text7_GotFocus()
    Text7.SelStart = 0
    Text7.SelLength = Len(Text7.Text)
End Sub

Private Sub Text7_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text7) Then
            Text7.Text = ADecimal(gbSepDec, Text7.Text)
            'Subtotal
            xTot = Text7.Text - CDbl(Text11.Text) - CDbl(Text16.Text)
            
            'Text2.Text = ADecimal(gbSepDec, CDbl(Text7.Text) / (1 + (CDbl(Text5.Text) / 100)))
            'Text3.Text = ADecimal(gbSepDec, CDbl(Text7.Text) - CDbl(Text2.Text
            
            Text2.Text = ADecimal(gbSepDec, CDbl(xTot) / (1 + (CDbl(Text5.Text) / 100)))
            Text3.Text = ADecimal(gbSepDec, CDbl(xTot) - CDbl(Text2.Text))
            '--------
            Command3D1.SetFocus
        Else
            Text7 = Format(0, "Fixed")
        End If
    End If
End Sub


