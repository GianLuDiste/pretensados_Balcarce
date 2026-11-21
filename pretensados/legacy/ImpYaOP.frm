VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form ImpYaOP 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Impresión de Orden de Pago"
   ClientHeight    =   1800
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4560
   Icon            =   "ImpYaOP.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1800
   ScaleWidth      =   4560
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdNoImp 
      Appearance      =   0  'Flat
      Caption         =   "Imp. &luego"
      Height          =   615
      Left            =   3240
      Picture         =   "ImpYaOP.frx":058A
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   960
      Width           =   1095
   End
   Begin VB.CommandButton cmdImp 
      Appearance      =   0  'Flat
      Caption         =   "&Imp. ahora"
      Height          =   615
      Left            =   3240
      Picture         =   "ImpYaOP.frx":0B14
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   240
      Width           =   1095
   End
   Begin VB.Frame Panel3D3 
      Height          =   1455
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   2895
      Begin Crystal.CrystalReport CrystalReport1 
         Left            =   2400
         Top             =   840
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         PrintFileLinesPerPage=   60
      End
      Begin VB.TextBox IntText2 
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
         ForeColor       =   &H00000080&
         Height          =   255
         Left            =   1200
         TabIndex        =   2
         Text            =   "0"
         Top             =   360
         Width           =   1095
      End
      Begin VB.TextBox Text1 
         Alignment       =   2  'Center
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1200
         TabIndex        =   1
         Text            =   "1"
         Top             =   840
         Width           =   1095
      End
      Begin VB.Label Label6 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Nº OP"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   480
         TabIndex        =   4
         Top             =   360
         Width           =   450
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Copias:"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   480
         TabIndex        =   3
         Top             =   840
         Width           =   525
      End
   End
End
Attribute VB_Name = "ImpYaOP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Impre As Recordset


Private Sub cmdImp_Click()
    IM.Execute "Delete * from IMPRESION"
    
    Set Snp = Nothing

    xCons = "Impresion_OP_Valores"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Nro = IntText2.Tag
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)

    If Snp.RecordCount > 0 Then
        Snp.MoveFirst
        
        Do Until Snp.EOF
            Impre.AddNew
            Impre("0") = Snp("Nro-OP")
            Impre("1") = Snp("Razon-Social")
            Impre("2") = Snp("Movimientos.Fecha")
            Impre("3") = Snp("Direccion")
            Impre("4") = Snp("Telefono") & " / " & Snp("Fax")
            Impre("5") = Snp("Ciudades.Descripcion")
            Impre("6") = Snp("Cod-Postal")
            Impre("7") = Snp("CUIT")
            Impre("8") = "VALORES ENTREGADOS Y RETENCIONES"
            Impre("9") = Snp("Carteras.Descripcion")
            Impre("10") = Snp("Comprobante")
            Impre("11") = Snp("Det-Banco")
            Impre("12") = Snp("Fecha-Vto")
            Impre("13") = APunto(Snp("Creditos"), gbSepDec)
            Impre.Update
        
            Snp.MoveNext
        Loop
    End If

    Set Snp = Nothing
    xCons = "Impresion_OP_Cbtes"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Nro = IntText2.Tag
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveFirst
        
        Do Until Snp.EOF
            Impre.AddNew
            Impre("0") = Snp("Nro-OP")
            Impre("1") = Snp("Razon-Social")
            Impre("2") = Snp("Movimientos.Fecha")
            Impre("3") = Snp("Direccion")
            Impre("4") = Snp("Telefono") & " / " & Snp("Fax")
            Impre("5") = Snp("Descripcion")
            Impre("6") = Snp("Cod-Postal")
            Impre("7") = Snp("CUIT")
            Impre("8") = "DETALLE DE DOCUMENTOS CANCELADOS"
            Impre("9") = " "
            Impre("10") = Snp("Letra") & " " & Format(Snp("Sucursal"), "0000") & "-" & Format(Snp("Nro-Fac"), "00000000")
            Impre("11") = Snp("Doc")
            'Impre("12") = Snp("Cta Cte Prv.Fecha")
            Impre("12") = Snp("Facturas Prv.Fecha")
            Impre("13") = APunto(Snp("Importe") * (-1), gbSepDec)
            Impre.Update
        
            Snp.MoveNext
        Loop
    End If
     
    For cop = 1 To Val(Text1.Text)
        ListadoI "OP", CrystalReport1
    Next cop

    Unload Me
End Sub

Private Sub cmdNoImp_Click()
    Unload Me
End Sub

Private Sub Form_Activate()
    If IntText2.Locked = True Then
        Text1.SetFocus
    Else
        IntText2.SetFocus
    End If
End Sub

Private Sub Form_Load()
    Set Impre = IM.OpenRecordset("IMPRESION")
End Sub

Private Sub IntText2_GotFocus()
    IntText2.SelStart = 0
    IntText2.SelLength = Len(IntText2.Text)
End Sub


Private Sub IntText2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Set Mov = DB.OpenRecordset("Movimientos")
    
        Mov.Index = "Nro-OP"
        Mov.Seek "=", Format(IntText2.Text, "00000000")
        If Mov.NoMatch Then
            MsgBox "No existe la OP Nº " & IntText2.Text, vbCritical
        Else
            IntText2.Tag = Mov("Numero")
        End If
        
        Set Mov = Nothing
        
        Text1.SetFocus
    End If
End Sub






Private Sub Text1_GotFocus()
    Text1.SelStart = 0
    Text1.SelLength = Len(Text1.Text)
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Not IsNumeric(Text1.Text) Then
            Text1.Text = 1
        Else
            cmdImp.SetFocus
        End If
    End If
End Sub


