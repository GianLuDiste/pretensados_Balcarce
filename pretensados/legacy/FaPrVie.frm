VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form FactPrv 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Facturas de Proveedores"
   ClientHeight    =   6570
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7665
   Icon            =   "FactPrv.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6570
   ScaleWidth      =   7665
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox Text8 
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
      ForeColor       =   &H00008000&
      Height          =   315
      Left            =   1320
      Locked          =   -1  'True
      TabIndex        =   36
      Text            =   "Text8"
      ToolTipText     =   "Número Interno"
      Top             =   3840
      Width           =   450
   End
   Begin VB.TextBox Text7 
      Height          =   285
      Left            =   1320
      MaxLength       =   50
      TabIndex        =   13
      Text            =   "Text7"
      Top             =   4920
      Width           =   5535
   End
   Begin VB.CommandButton Command3D4 
      Appearance      =   0  'Flat
      Caption         =   "C&onsultar"
      Height          =   495
      Left            =   5640
      TabIndex        =   17
      Top             =   5760
      Width           =   1290
   End
   Begin VB.CommandButton Command3D3 
      Appearance      =   0  'Flat
      Caption         =   "&Borrar"
      Height          =   495
      Left            =   3360
      TabIndex        =   16
      ToolTipText     =   "Elimina el registro actual"
      Top             =   5760
      Width           =   1290
   End
   Begin VB.CommandButton Command3D2 
      Appearance      =   0  'Flat
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   495
      Left            =   1920
      TabIndex        =   15
      ToolTipText     =   "Cancela las modificaciones"
      Top             =   5760
      Width           =   1290
   End
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Caption         =   "&Grabar"
      Height          =   495
      Left            =   480
      TabIndex        =   14
      ToolTipText     =   "Guarda los cambios efectuados"
      Top             =   5760
      Width           =   1290
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Left            =   3480
      MaxLength       =   4
      TabIndex        =   8
      Text            =   "Text1"
      ToolTipText     =   "Nro. impreso de la factura"
      Top             =   3840
      Width           =   1095
   End
   Begin VB.TextBox Text12 
      Height          =   285
      Left            =   5640
      MaxLength       =   8
      TabIndex        =   9
      Text            =   "Text12"
      ToolTipText     =   "Nro. impreso de la factura"
      Top             =   3840
      Width           =   1275
   End
   Begin VB.ComboBox Combo3 
      Appearance      =   0  'Flat
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   1800
      Sorted          =   -1  'True
      TabIndex        =   7
      Text            =   "Combo3"
      Top             =   3840
      Width           =   615
   End
   Begin VB.TextBox Text15 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00008000&
      Height          =   285
      Left            =   5640
      MaxLength       =   50
      TabIndex        =   12
      Text            =   "0.00"
      Top             =   4320
      Width           =   1275
   End
   Begin VB.TextBox IntText1 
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
      Left            =   1560
      TabIndex        =   0
      Text            =   "0"
      ToolTipText     =   "Número Interno"
      Top             =   480
      Width           =   1095
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   1320
      TabIndex        =   10
      ToolTipText     =   "Fecha de la factura"
      Top             =   4320
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   529
      _Version        =   327680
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
      Left            =   3480
      TabIndex        =   11
      ToolTipText     =   "Fecha de vencimiento"
      Top             =   4320
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   529
      _Version        =   327680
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
   Begin VB.Frame Frame3 
      Caption         =   "    Datos del Proveedor    "
      Height          =   2295
      Left            =   360
      TabIndex        =   23
      Top             =   1200
      Width           =   6855
      Begin VB.ComboBox Combo1 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1200
         Sorted          =   -1  'True
         TabIndex        =   1
         Text            =   "Combo1"
         Top             =   480
         Width           =   5295
      End
      Begin VB.TextBox Text5 
         Height          =   285
         Left            =   4560
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   4
         Text            =   "Text5"
         Top             =   1320
         Width           =   1935
      End
      Begin VB.TextBox Text4 
         Height          =   285
         Left            =   1200
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   3
         Text            =   "Text4"
         Top             =   1320
         Width           =   2655
      End
      Begin VB.TextBox Text2 
         Height          =   285
         Left            =   1200
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   2
         Text            =   "Text2"
         Top             =   960
         Width           =   5295
      End
      Begin VB.TextBox Text6 
         Height          =   285
         Left            =   4560
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   6
         Text            =   "Text6"
         Top             =   1680
         Width           =   1935
      End
      Begin VB.TextBox Text3 
         Height          =   285
         Left            =   1200
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   5
         Text            =   "Text3"
         Top             =   1680
         Width           =   2655
      End
      Begin VB.Label Label7 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Razón"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   360
         TabIndex        =   30
         Top             =   435
         Width           =   465
      End
      Begin VB.Label Label5 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fax"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   4080
         TabIndex        =   29
         Top             =   1320
         Width           =   255
      End
      Begin VB.Label Label6 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Teléfono"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   360
         TabIndex        =   28
         Top             =   1320
         Width           =   630
      End
      Begin VB.Label Label8 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Dirección"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   360
         TabIndex        =   27
         Top             =   960
         Width           =   675
      End
      Begin VB.Label Label11 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "CUIT"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   4080
         TabIndex        =   26
         Top             =   1680
         Width           =   375
      End
      Begin VB.Label Label9 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "I.V.A."
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   360
         TabIndex        =   25
         Top             =   1680
         Width           =   390
      End
      Begin VB.Label Label10 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Social"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   360
         TabIndex        =   24
         Top             =   645
         Width           =   435
      End
   End
   Begin VB.Label Label13 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Detalle"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   720
      TabIndex        =   35
      Top             =   4920
      Width           =   495
   End
   Begin VB.Label Label12 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Total $"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   5040
      TabIndex        =   34
      Top             =   4320
      Width           =   495
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   720
      TabIndex        =   33
      Top             =   3840
      Width           =   315
   End
   Begin VB.Label Label21 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Sucursal"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   2760
      TabIndex        =   32
      Top             =   3840
      Width           =   615
   End
   Begin VB.Label Label19 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Número"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   4920
      TabIndex        =   31
      Top             =   3840
      Width           =   555
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "- NUEVA FACTURA -"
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
      Left            =   4680
      TabIndex        =   22
      Top             =   480
      Visible         =   0   'False
      Width           =   2040
   End
   Begin VB.Label Label28 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Nro. Int.:"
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
      Left            =   720
      TabIndex        =   21
      Top             =   480
      Width           =   780
   End
   Begin VB.Label Label14 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "< 0 = Nueva >"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   3000
      TabIndex        =   20
      Top             =   480
      Width           =   1020
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   720
      TabIndex        =   19
      Top             =   4320
      Width           =   450
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Fec.Vto."
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   2760
      TabIndex        =   18
      Top             =   4320
      Width           =   600
   End
End
Attribute VB_Name = "FactPrv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Prov As Recordset
Dim TIva As Recordset
Dim Factura As Recordset
Dim CC As Recordset
Dim Contador As Recordset
Private Sub Alta()
    Command3D1.Enabled = True
    Command3D2.Enabled = True
    Command3D3.Enabled = False
    Command3D4.Enabled = False
    Label1.Visible = True
    '-----------------------------------------------------
    Combo1.SetFocus '<<<
End Sub

Private Sub DatosPrv()
    Prov.Index = "Codigo"
    Prov.Seek "=", Combo1.Tag
    If Not Prov.NoMatch Then
        If Prov("Direccion") <> "" Then Text2 = Prov("Direccion")
        If Prov("Telefono") <> "" Then Text4 = Prov("Telefono")
        If Prov("Fax") <> "" Then Text5 = Prov("Fax")
        Call Traigo(Me, TIva, "Codigo", Prov("Iva"), "Descripcion", Text3)
        If Prov("Cuit") <> "" Then Text6 = Prov("Cuit")
    End If
End Sub

Private Sub Grabo()
    On Error GoTo ErrorHandler
    DB.BeginTrans
    If IntText1.Text = 0 Then
        'Contador------------------------
        Contador.MoveFirst
        x = Contador("Ultimo")
        x = x + 1
        Contador.Edit
        Contador("Ultimo") = x
        Contador.Update
        IntText1.Text = x
        '--------------------------------
        Factura.AddNew
        Factura("Nro-Int") = IntText1   '<<<
    Else
        Factura.Index = "Nro-Int"    '<<<
        Factura.Seek "=", Trim(IntText1)     '<<<
        Factura.Edit '<<<
    End If
    'Cabecera <<< --------------------------
    Factura("Proveedor") = Trim(Combo1.Tag)
    If IsDate(DateText1) Then
        Factura("Fecha") = DateText1
    Else
        Factura("Fecha") = Null
    End If
    Factura("Letra") = Combo3.Text
    Factura("Sucursal") = Text1
    Factura("Nro-Fac") = Text12
    If IsDate(DateText2) Then
        Factura("Fecha-Vto") = DateText2
    Else
        Factura("Fecha-Vto") = Null
    End If
    Factura("Detalle") = Text7
    Factura("Importe-Total") = Val(Text15)
    Factura("Importe-Neto") = Val(Text15)
    Factura("Doc") = "FAP"
    Factura.Update  '<<<
    'Cta. Cte. <<< ---------------------------------------------
    If Label1.Visible = True Then
        CC.AddNew
        CC("Nro-Deuda") = Trim(IntText1.Text)
    Else
        CC.Index = "Deuda+Doc"
        CC.Seek "=", IntText1.Text, "FAP"
        CC.Edit
    End If
    CC("Proveedor") = Combo1.Tag
    If IsDate(DateText1) Then
        CC("Fecha") = DateText1
    Else
        CC("Fecha") = Null
    End If
    CC("Creditos") = Val(Text15)
    CC("Importe") = Val(Text15)
    CC("Saldo") = Val(Text15)
    CC("Doc") = "FAP"
    CC.Update
    
    DB.CommitTrans
    MsgBox "Factura Nº: " & IntText1, 64
    '------------------- <Fin> ---------------------------
    Call Command3D2_Click
    Exit Sub

ErrorHandler:
    MsgBox "Operación Anulada", 16
    DB.Rollback
    Call Command3D2_Click
    Exit Sub
End Sub

Private Sub Limpio()
    Label1.Visible = False
    IntText1.Locked = False: IntText1.Text = 0
    Text1 = ""
    Text2 = ""
    Text3 = ""
    Text4 = ""
    Text5 = ""
    Text6 = ""
    Text7 = ""
    Text8 = ""
    Text12 = ""
    Text15 = ""
    Combo1.Clear
    Combo1.Text = ""
    Combo1.Tag = ""
    Combo3.Text = ""
    Combo3.Tag = ""
    Call BorroFechaL(DateText1)
    Call BorroFechaL(DateText2)
    '-------------------------------
    Command3D1.Enabled = False
    Command3D2.Enabled = False
    Command3D3.Enabled = False
    Command3D4.Enabled = True
End Sub


Private Sub TraigoDatos()
    Command3D1.Enabled = True
    Command3D2.Enabled = True
    Command3D3.Enabled = True
    Command3D4.Enabled = False
    '-------------------------------------------------------
    'Campos <<<
    IntText1 = Factura("Nro-Int")
    Call Traigo(Me, Prov, "Codigo", Factura("Proveedor"), "Razon-Social", Combo1)
    Call DatosPrv
    If IsDate(Factura("Fecha")) Then DateText1 = Format(Factura("Fecha"), "dd/mm/yyyy")
    If IsDate(Factura("Fecha-Vto")) Then DateText2 = Format(Factura("Fecha-Vto"), "dd/mm/yyyy")
    If Factura("Importe-Neto") <> "" Then Text15 = Format(Factura("Importe-Neto"), "Fixed")
    If Factura("Letra") <> "" Then
        Combo3.Text = Factura("Letra")
        Combo3.Tag = Factura("Letra")
    End If
    If Factura("Sucursal") <> "" Then Text1 = Format(Factura("Sucursal"), "0000")
    If Factura("Nro-Fac") <> "" Then Text12 = Format$(Factura("Nro-Fac"), "00000000")
    If Factura("Detalle") <> "" Then Text7 = Factura("Detalle")
    If Factura("Doc") <> "" Then Text8 = Factura("Doc")
    'Si tiene algún pago no la puede borrar
    CC.Index = "Deuda+Doc"
    CC.Seek "=", IntText1.Text, "FAP"
    If Not CC.NoMatch Then
        If CC("Saldo") <> CC("Importe") Then Command3D3.Enabled = False
    End If
    'Si no es FAP
    If Factura("Doc") <> "FAP" Then
        Command3D1.Enabled = False
        Command3D3.Enabled = False
    End If
End Sub

Private Sub ValidoDatos()
    Call Valido(Me, Prov, "Razon-Social", Combo1.Text, "Codigo", Combo1)
    If EncontroVal = 1 Then
        Combo1.Text = ""
        Combo1.Tag = ""
        Combo1.SetFocus
        Exit Sub
    End If
    If Combo3.Text <> "A" And Combo3.Text <> "B" And Combo3.Text <> "C" Then
        EncontroVal = 1
        Combo3.Text = ""
        Combo3.SetFocus
        Exit Sub
    End If
    If Not IsNumeric(Text1) Then
        EncontroVal = 1
        Text1 = ""
        Text1.SetFocus
        Exit Sub
    End If
    If Not IsNumeric(Text12) Then
        EncontroVal = 1
        Text12 = ""
        Text12.SetFocus
        Exit Sub
    Else
        If Val(Text12) = 0 Then
            EncontroVal = 1
            Text12.SetFocus
            Exit Sub
        End If
    End If
    If Not IsDate(DateText1) Then
        Call BorroFechaL(DateText1)
        EncontroVal = 1
        DateText1.SetFocus
        Exit Sub
    End If
    If Not IsDate(DateText2) Then
        Call BorroFechaL(DateText2)
        EncontroVal = 1
        DateText2.SetFocus
        Exit Sub
    Else
        If DateValue(DateText2) < DateValue(DateText1) Then
            EncontroVal = 1
            Call BorroFechaL(DateText2)
            DateText2.SetFocus
            Exit Sub
        End If
    End If
    If Not IsNumeric(Text15) Then
        EncontroVal = 1
        Text15 = ""
        Text15.SetFocus
        Exit Sub
    Else
        If Val(Text15) = 0 Then
            EncontroVal = 1
            Text15.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub Verifico()
    Factura.Index = "Nro-Int"
    Factura.Seek "=", IntText1
    If Not Factura.NoMatch Then
'        If Factura("Estado") <> "P" Then
'            EncontroVal = 1
'            MsgBox "La orden tiene artículos entregados. No puede borrarse", vbCritical
'            Exit Sub
'        End If
    End If
End Sub

Private Sub Combo1_GotFocus()
    Call Foco(Combo1)
End Sub


Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BCombo(Me, Combo1, "Proveedores", "Razon-Social", "Codigo", 2, "", Prov) '<<<
        If Combo1.Tag <> "" Then
            Call DatosPrv
            Combo3.SetFocus
        End If
    End If
End Sub





Private Sub Combo3_GotFocus()
    Call Foco(Combo3)
End Sub


Private Sub Combo3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Combo3.Text <> "" Then
            If Combo3.Text = "A" Or Combo3.Text = "B" Or Combo3.Text = "C" Then
                Combo3.Tag = Combo3.Text
                Text1.SetFocus
            Else
                Combo3.Text = ""
                Combo3.Tag = ""
            End If
        End If
    End If
End Sub







Private Sub Command3D1_Click()
    EncontroVal = 0
    Call ValidoDatos
    If EncontroVal = 0 Then Call Grabo
End Sub


Private Sub Command3D2_Click()
    Call Limpio
    IntText1.SetFocus
End Sub

Private Sub Command3D3_Click()
    EncontroVal = 0
    Call Verifico
    If EncontroVal = 0 Then
        res = MsgBox("¿ Confirma borrar la Factura ?", 36)
        If res = 6 Then
            On Error GoTo ErrorHandlerB
            DB.BeginTrans
            'Borro Cabecera y Cta.Cte. (no hay ítems)
            DB.Execute "Delete * from [FACTURAS PRV] where [NRO-INT] = " & IntText1
            DB.Execute "Delete * from [CTA CTE PRV] where DOC = 'FAP' and [NRO-DEUDA] = " & IntText1
            DB.CommitTrans
            Call Command3D2_Click
        Else
            Exit Sub
        End If
    Else
        MsgBox "No puede eliminarse", 16
    End If
    Exit Sub
    
ErrorHandlerB:
    MsgBox "Operación Anulada", 16
    DB.Rollback
    Call Command3D2_Click
    Exit Sub
End Sub


Private Sub Command3D4_Click()
    gOC = 0
    BusqFacP.Show 1
    If gOC > 0 Then
        IntText1 = gOC
        Call IntText1_KeyPress(13)
    End If
End Sub


Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText1 <> "" Then
            If IsDate(DateText1) Then
                DateText2.SetFocus
            Else
                Call BorroFechaL(DateText1)
            End If
        End If
    End If
End Sub


Private Sub DateText2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText2 <> "" Then
            If IsDate(DateText2) Then
                If DateValue(DateText2) < DateValue(DateText1) Then
                    Call BorroFechaL(DateText2)
                Else
                    Text15.SetFocus
                End If
            Else
                Call BorroFechaL(DateText2)
            End If
        End If
    End If
End Sub





Private Sub Form_Load()
    Call CentraForm(Me)
    Set Prov = DB.OpenRecordset("Proveedores")
    Set TIva = DB.OpenRecordset("Iva")
    Set Factura = DB.OpenRecordset("Facturas Prv")
    Set Contador = DB.OpenRecordset("Contador Fact Prv")
    Set CC = DB.OpenRecordset("Cta Cte Prv")
    Call Limpio
    Combo3.AddItem "A": Combo3.AddItem "B": Combo3.AddItem "C"
End Sub








Private Sub IntText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(IntText1) Then
            Factura.Index = "Nro-Int"
            Factura.Seek "=", IntText1
            If Factura.NoMatch Then
                IntText1.Text = 0
                IntText1.Locked = True
                Text8 = "FAP"
                Call Alta
                Exit Sub
            Else
                IntText1.Locked = True
                Label1.Visible = False
                Call TraigoDatos
                Command3D2.SetFocus
            End If
        Else
            IntText1 = 0
        End If
    End If
End Sub









Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text1) Then
            Text1 = Format(Text1, "0000")
            Text12.SetFocus
        Else
            Text1 = ""
        End If
    End If
End Sub


Private Sub Text12_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text12) Then
            Text12 = Format(Text12, "00000000")
            'Miro si existe
            Factura.Index = "Doc+Nro-Fac"
            Factura.Seek "=", "FAP", Combo1.Tag, Text12
            If Factura.NoMatch Then
                DateText1.SetFocus
            Else
                MsgBox "Ya existe!", vbCritical
                Text12 = ""
            End If
        Else
            Text12 = ""
        End If
    End If
End Sub


Private Sub Text15_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text15) Then
            Text15 = Format(Text15, "Fixed")
            Text7.SetFocus
        Else
            Text15 = ""
        End If
    End If
End Sub


Private Sub Text7_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Command3D1.Enabled = True Then Command3D1.SetFocus
    End If
End Sub


