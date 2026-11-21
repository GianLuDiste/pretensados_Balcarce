VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form ND 
   Appearance      =   0  'Flat
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Emisión de Notas de Débito"
   ClientHeight    =   4035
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
   Icon            =   "nd.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4035
   ScaleWidth      =   7320
   StartUpPosition =   2  'CenterScreen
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
      Locked          =   -1  'True
      MaxLength       =   8
      TabIndex        =   23
      Text            =   "Text12"
      ToolTipText     =   "Nro. impreso de la factura"
      Top             =   1560
      Width           =   1225
   End
   Begin VB.CommandButton Command1 
      Appearance      =   0  'Flat
      Height          =   510
      Left            =   5640
      Picture         =   "nd.frx":058A
      Style           =   1  'Graphical
      TabIndex        =   22
      ToolTipText     =   "Buscar"
      Top             =   2280
      Width           =   735
   End
   Begin VB.CommandButton Command2 
      Appearance      =   0  'Flat
      Height          =   510
      Left            =   5640
      Picture         =   "nd.frx":0B14
      Style           =   1  'Graphical
      TabIndex        =   21
      ToolTipText     =   "Borrar"
      Top             =   2880
      Width           =   735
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
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   4200
      Sorted          =   -1  'True
      TabIndex        =   5
      Text            =   "Combo2"
      Top             =   1560
      Width           =   975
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
      Left            =   3120
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   1560
      Width           =   615
   End
   Begin VB.TextBox Text3 
      Alignment       =   1  'Right Justify
      ForeColor       =   &H00008000&
      Height          =   285
      Left            =   2835
      Locked          =   -1  'True
      TabIndex        =   8
      Text            =   "0.00"
      Top             =   2640
      Width           =   1215
   End
   Begin VB.TextBox Text2 
      Alignment       =   1  'Right Justify
      ForeColor       =   &H00008000&
      Height          =   285
      Left            =   2835
      TabIndex        =   6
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
      Width           =   5415
   End
   Begin VB.TextBox Text5 
      Alignment       =   1  'Right Justify
      ForeColor       =   &H00008000&
      Height          =   285
      Left            =   2115
      TabIndex        =   7
      Text            =   "0.00"
      Top             =   2640
      Width           =   615
   End
   Begin VB.TextBox Text7 
      Alignment       =   1  'Right Justify
      ForeColor       =   &H00008000&
      Height          =   285
      Left            =   2835
      TabIndex        =   9
      Text            =   "0.00"
      Top             =   3000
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
      Picture         =   "nd.frx":109E
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   2880
      Width           =   1170
   End
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Caption         =   "&Grabar ND"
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
      Picture         =   "nd.frx":1AA0
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   2280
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
      MaxLength       =   50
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
   Begin VB.Label Label19 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Nro."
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
      Left            =   5280
      TabIndex        =   24
      Top             =   1560
      Width           =   300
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
      TabIndex        =   20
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
      Left            =   2760
      TabIndex        =   19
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
      Left            =   1515
      TabIndex        =   18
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
      TabIndex        =   17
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
      Left            =   1515
      TabIndex        =   16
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
      Left            =   1515
      TabIndex        =   15
      Top             =   3000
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
      TabIndex        =   13
      Top             =   1560
      Width           =   450
   End
   Begin VB.Label Label9 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Detalle ND"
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
      TabIndex        =   14
      Top             =   1200
      Width           =   780
   End
   Begin VB.Label Label15 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente"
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
      TabIndex        =   12
      Top             =   480
      Width           =   480
   End
End
Attribute VB_Name = "ND"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Clte As Recordset
Dim TIva As Recordset
Dim Sucu As Recordset
Dim Fact As Recordset
Dim ItFac As Recordset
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
        BCombo Me, Combo1, "Clientes", "Razon-Social", "Codigo", 2, "", Clte
        If Combo1.Tag <> "" Then
            Traigo Me, TIva, "Codigo", Clte("Iva"), "Descripcion", Text4
            Text1.SetFocus
        End If
    End If
End Sub

Private Sub Combo2_GotFocus()
    Foco Combo2
End Sub


Private Sub Combo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo2, "Sucursales", "DESCRIPCION", "CODIGO", 2, "", Sucu
        If Combo2.Tag <> "" Then Text2.SetFocus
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
            Combo2.SetFocus
        Else
            Combo3.Tag = ""
        End If
    End If
End Sub


Private Sub Command1_Click()
    gOC = 0
    BusqxNro.Text1 = "ND"
    BusqxNro.Show 1
    If gOC > 0 Then TraigoxNI
    Command3D2.SetFocus
End Sub

Private Sub Command2_Click()
    If InStr(Permiso, "B") = 0 Then
        MsgBox "No tiene autorización para dar de Baja", vbCritical
        Exit Sub
    End If
    
    NI = InputBox("Ingrese el Nro. Interno de la ND a borrar")
    If IsNumeric(NI) Then
        gOC = Val(NI)
        TraigoxNI
        If Mal = "no" Then
            'Si no es ND
            If Fact("Doc") <> "ND" Then
                MsgBox "El número no corresponde a una ND !", vbExclamation
                Command3D2_Click
                Exit Sub
            End If
            'Si ya fue impresa no se puede borrar
            If Val(Fact("Nro-Fac")) > 0 Then
                MsgBox "ND impresa. No puede borrarse", vbCritical
                Command3D2_Click
                Exit Sub
            End If
            '...o si tiene algún pago tampoco
            Cta.Index = "Deuda+Doc"
            Cta.Seek "=", gOC, "ND"
            If Not Cta.NoMatch Then
                If Cta("Saldo") <> Cta("Importe") Then
                    MsgBox "ND ya aplicada. No puede borrarse", vbCritical
                    Command3D2_Click
                    Exit Sub
                End If
            End If
            res = MsgBox("¿ Confirma borrar la ND " & NI & " ?", 36)
            If res = 6 Then
                'Borro Cabecera, Items y Cta.Cte.
                DB.Execute "Delete * from [FACTURAS] where [NRO-INT] = " & NI
                DB.Execute "Delete * from [FACTURAS ITEMS] where [NRO-INT] = " & NI
                DB.Execute "Delete * from [CTA CTE] where DOC = 'ND' and [NRO-DEUDA] = " & NI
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
        MandoND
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
    ItFac.Index = "Nro-Int"
    Fact.Index = "Nro-Int"
    Fact.Seek "=", gOC
    If Fact.NoMatch Then
        Mal = "si"
        MsgBox "ND inexistente!", vbExclamation
    Else
        Traigo Me, Clte, "Codigo", Fact("Cliente"), "Razon-Social", Combo1
        Traigo Me, TIva, "Codigo", Clte("Iva"), "Descripcion", Text4
        If IsDate(Fact("Fecha")) Then DateText1 = Format(Fact("Fecha"), "dd/mm/yyyy")
        Select Case Fact("Letra")
            Case "A"
                Combo3.ListIndex = 0
            Case "B"
                Combo3.ListIndex = 1
            Case "X"
                Combo3.ListIndex = 2
            Combo3.Tag = Combo3.Text
        End Select
        If Fact("Sucursal") <> "" Then
            Traigo Me, Sucu, "Codigo", Fact("Sucursal"), "Descripcion", Combo2
            Combo2.Text = Format(Combo2.Text, "0000")
        End If
        If Fact("Nro-Fac") <> "" Then Text12 = Format$(Fact("Nro-Fac"), "00000000")
        If Fact("Importe-Total") <> "" Then Text2.Text = ADecimal(gbSepDec, Fact("Importe-Total"))
        If Fact("Porc-Iva") <> "" Then Text5.Text = ADecimal(gbSepDec, Fact("Porc-Iva"))
        If Fact("Importe-Iva") <> "" Then Text3.Text = ADecimal(gbSepDec, Fact("Importe-Iva"))
        If Fact("Importe-Neto") <> "" Then Text7.Text = ADecimal(gbSepDec, Fact("Importe-Neto"))
        'Detalle
        ItFac.Seek "=", gOC
        If Not ItFac.NoMatch Then
            If ItFac("Detalle") <> "" Then Text1 = ItFac("Detalle")
        End If
   End If
End Sub


Private Sub Form_Load()
    Set ContDeudas = DB.OpenRecordset("CONTADOR FACTURAS")
    Set Clte = DB.OpenRecordset("CLIENTES")
    Set TIva = DB.OpenRecordset("IVA")
    Set Sucu = DB.OpenRecordset("SUCURSALES")
    Set Fact = DB.OpenRecordset("FACTURAS")
    Set ItFac = DB.OpenRecordset("FACTURAS ITEMS")
    Set Cta = DB.OpenRecordset("CTA CTE")
    Limpio
    Lleno Sucu, Combo2, "Descripcion"
    Combo3.AddItem "A": Combo3.AddItem "B": Combo3.AddItem "X"
    
    Permiso = qPermisos(ByVal gbNivel, "FAC05")
End Sub

Private Sub Limpio()
    Combo1.Clear: Combo1.Text = "": Combo1.Tag = ""
    Combo3.ListIndex = -1: Combo3.Tag = ""
    Combo2.ListIndex = -1: Combo2.Tag = ""
    Text1.Text = ""
    DateText1 = Format(Date, "dd/mm/yyyy")
    Text4 = ""
    Text5 = ""
    Text6 = ""
    Text2 = ""
    Text3 = ""
    Text7 = ""
    Text12 = ""
    Command3D1.Enabled = True
    Command2.Enabled = True
End Sub

Private Sub MandoND()
    Cliente = Combo1.Tag
    
    'Nuevo #Deuda
    ContDeudas.MoveFirst
    ProxDeu = ContDeudas("Ultimo") + 1
    ContDeudas.Edit
    ContDeudas("Ultimo") = ProxDeu
    ContDeudas.Update
    'Cabecera <<< ------------------------------
    Fact.AddNew
    Fact("Nro-Int") = ProxDeu
    Fact("Cliente") = Trim(Combo1.Tag)
    If IsDate(DateText1) Then
        Fact("Fecha") = DateText1
    Else
        Fact("Fecha") = Null
    End If
    Fact("Letra") = Combo3.Text
    Fact("Sucursal") = Combo2.Tag
    If IsDate(DateText1) Then
        Fact("Fecha-Vto") = DateText1
    Else
        Fact("Fecha-Vto") = Null
    End If
    Fact("Importe-Total") = CDbl(Text2)
    Fact("Porc-Iva") = CDbl(Text5)
    Fact("Importe-Iva") = CDbl(Text3)
    Fact("Importe-Neto") = CDbl(Text7)
    Fact("Doc") = "ND"
    Fact("Mov_Int") = IIf(Combo3.Text = "X", "S", "N")
    Fact.Update  '<<<
    'Ítems <<< ------------------------------
    ItFac.AddNew
    ItFac("Nro-Int") = ProxDeu
    ItFac("Cliente") = Combo1.Tag
    ItFac("Detalle") = Trim(Text1)
    ItFac("Cantidad") = 1
    ItFac("Importe-Neto") = CDbl(Text2)
    ItFac("Neto-Exento") = CDbl(Text2)
    ItFac("Nro-Rem") = 0
    ItFac("Doc") = "ND"
    ItFac.Update
    'Cta. Cte. <<< -----------------------------
    Cta.AddNew
    Cta("Nro-Deuda") = ProxDeu
    Cta("Cliente") = Combo1.Tag
    If IsDate(DateText1) Then
        Cta("Fecha") = DateText1
    Else
        Cta("Fecha") = Null
    End If
    Cta("Nro-Pago") = 0
    Cta("Debitos") = CDbl(Text7)
    Cta("Creditos") = 0
    Cta("Importe") = CDbl(Text7)
    Cta("Saldo") = CDbl(Text7)
    Cta("Doc") = "ND"
    Cta("Mov_Int") = IIf(Combo3.Text = "X", "S", "N")
    Cta.Update
    '-------------------------------------------
    MsgBox "ND Nº: " & ProxDeu, 64
    'Impresión ND >>>
    gDeuda = Val(ProxDeu)
    ImpYaND.Combo1.Text = Combo3.Text
    ImpYaND.Combo2.Text = Combo2.Text
    ImpYaND.Show 1
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text1 <> "" Then DateText1.SetFocus
    End If
End Sub

Private Sub ValidoDatos()
    Valido Me, Clte, "Razon-Social", Combo1.Text, "Codigo", Combo1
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
        t = CDbl(Text2.Text) * CDbl(Text5.Text) / 100
        Text3.Text = ADecimal(gbSepDec, t)
        Text7.Text = ADecimal(gbSepDec, t + CDbl(Text2.Text))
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
    Valido Me, Sucu, "Descripcion", Combo2.Text, "Codigo", Combo2
    If EncontroVal = 1 Then
        Combo2.Text = ""
        Combo2.SetFocus
        Exit Sub
    End If
End Sub

Private Sub Verifico()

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
                '------------------------------
                Text5.SetFocus
            Else
                Text2.Text = ""
                Text3.Text = ""
            End If
        Else
            Text2.Text = ""
        End If
    End If
End Sub


Private Sub Text3_Change()
    Text3.Text = ADecimal(gbSepDec, Text3.Text)
End Sub


Private Sub Text5_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text5.Text) Then
            Text5.Text = ADecimal(gbSepDec, Text5.Text)
            '------------------------------
            t = CDbl(Text2.Text) * CDbl(Text5.Text) / 100
            Text3.Text = ADecimal(gbSepDec, t)
            Text7.Text = ADecimal(gbSepDec, t + CDbl(Text2))
            '------------------------------
            Command3D1.SetFocus
        Else
            Text5.Text = ""
        End If
    End If
End Sub





Private Sub Text7_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text7.Text) Then
            Text7.Text = ADecimal(gbSepDec, Text7.Text)
            'Subtotal
            Text2.Text = ADecimal(gbSepDec, CDbl(Text7.Text) / (1 + (CDbl(Text5.Text) / 100)))
            Text3.Text = ADecimal(gbSepDec, CDbl(Text7.Text) - CDbl(Text2.Text))
            '--------
            Command3D1.SetFocus
        Else
            Text7 = ""
        End If
    End If
End Sub


