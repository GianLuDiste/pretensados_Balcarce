VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form ImpYaOPD 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Impresión de Orden de Pago directa"
   ClientHeight    =   1800
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4560
   Icon            =   "ImpYaOPD.frx":0000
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
      Picture         =   "ImpYaOPD.frx":058A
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
      Picture         =   "ImpYaOPD.frx":0B14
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
         Caption         =   "Nº OPD"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   480
         TabIndex        =   4
         Top             =   360
         Width           =   570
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
Attribute VB_Name = "ImpYaOPD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Impre As Recordset


Private Sub cmdImp_Click()
    IM.Execute "Delete * from IMPRESION"
    
    Set Snp = Nothing

    xCons = "Impresion_OPD_Valores"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Nro = IntText2.Tag
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)

    If Snp.RecordCount > 0 Then
        Snp.MoveFirst
        
        Do Until Snp.EOF
            Impre.AddNew
            Impre("0") = Snp("Nro-OP")
            Impre("2") = Snp("Movimientos.Fecha")
            Impre("8") = "VALORES EMITIDOS"
            Choclo = Snp("Carteras.Descripcion")
            If Snp("Comprobante") <> "" Then Choclo = Choclo & " | N° " & Snp("Comprobante")
            If Snp("Det-Banco") <> "" Then Choclo = Choclo & " | Bco. " & Snp("Det-Banco")
            If Snp("Fecha-Vto") <> "" Then Choclo = Choclo & " | " & Snp("Fecha-Vto")
            Impre("10") = Choclo
            Impre("13") = APunto(Snp("Creditos"), gbSepDec)
            Impre.Update
        
            Snp.MoveNext
        Loop
    End If

    Set Snp = Nothing
    xCons = "Impresion_OPD_Cptos"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Nro = IntText2.Tag
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveFirst
        
        Do Until Snp.EOF
            Impre.AddNew
            Impre("0") = Snp("Nro-OP")
            Impre("2") = Snp("Movimientos.Fecha")
            Impre("8") = "CONCEPTOS ABONADOS"
            Impre("9") = " "
            Impre("10") = Snp("Comprobante")
            Impre("13") = APunto(Snp("Creditos") * (-1), gbSepDec)
            Impre.Update
        
            Snp.MoveNext
        Loop
    End If
     
    For cop = 1 To Val(Text1.Text)
        ListadoI "OPD", CrystalReport1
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
            MsgBox "No existe la OPD Nº " & IntText2.Text, vbCritical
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


