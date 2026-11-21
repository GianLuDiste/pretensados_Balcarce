VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form InfPago 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Informe de Deudas y Pagos"
   ClientHeight    =   2220
   ClientLeft      =   1785
   ClientTop       =   3570
   ClientWidth     =   5940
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
   HelpContextID   =   9500
   Icon            =   "InfPago.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2220
   ScaleWidth      =   5940
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox Check1 
      Caption         =   "Incluir OP directas"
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
      Height          =   255
      Left            =   480
      TabIndex        =   6
      Top             =   1320
      Width           =   2295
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
      Height          =   855
      Left            =   4680
      Picture         =   "InfPago.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   600
      Width           =   975
   End
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Caption         =   "&Imprimir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   3600
      Picture         =   "InfPago.frx":09CC
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   600
      Width           =   975
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   2040
      TabIndex        =   4
      Top             =   615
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
      Left            =   2040
      TabIndex        =   5
      Top             =   975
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
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   0
      Top             =   0
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      DiscardSavedData=   -1  'True
      PrintFileLinesPerPage=   60
      WindowShowRefreshBtn=   -1  'True
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Facturas al día"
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
      TabIndex        =   2
      Top             =   975
      Width           =   1065
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Saldo inicial al día"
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
      TabIndex        =   3
      Top             =   615
      Width           =   1290
   End
End
Attribute VB_Name = "InfPago"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Qry As QueryDef
Dim Snp As Recordset
Dim Impre As Recordset
Dim Prov As Recordset

Dim Permiso As String
Private Sub Command3D1_Click()
    If InStr(Permiso, "I") = 0 Then
        MsgBox "No tiene autorización para Imprimir", vbCritical
        Exit Sub
    End If
    
    EncontroVal = 0
    ValidoDatos
    If EncontroVal = 0 Then Imprimo
End Sub

Private Sub Command3D2_Click()
    Limpio
    DateText1.SetFocus
End Sub

Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText1.Text <> "__/__/____" Then
            If IsDate(DateText1) Then
                DateText2.SetFocus
            Else
                BorroFechaL DateText1
            End If
        End If
    End If
End Sub

Private Sub DateText2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText2.Text <> "__/__/____" Then
            If Not IsDate(DateText2) Then
                BorroFechaL DateText2
            Else
                If DateValue(DateText2) < DateValue(DateText1) Then
                    BorroFechaL DateText2
                Else
                    Command3D1.SetFocus
                End If
            End If
        End If
    End If
End Sub

Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Consultar", vbCritical
        Unload Me
    End If
    DateText1.SetFocus
End Sub

Private Sub Form_Load()
    Set Prov = DB.OpenRecordset("PROVEEDORES")
        Prov.Index = "Codigo"
    Set Impre = IM.OpenRecordset("IMPRESION")
    Limpio
    Permiso = qPermisos(ByVal gbNivel, "PRV11")
End Sub

Private Sub Imprimo()
    IM.Execute "DELETE * FROM IMPRESION"
    
    Set Qry = DB.QueryDefs("Deudas y Pagos")
    Qry!Prov = "*"
    Qry!Fec1 = DateText1
    Qry!Fec2 = DateText2
    Set Snp = Qry.OpenRecordset()
    If Snp.RecordCount <> 0 Then
        Snp.MoveFirst
        Do Until Snp.EOF
            'Miro si no es todo cero
            sss = Val(Snp("SI")) + Val(Snp("Fac")) + Val(Snp("Deb")) + Val(Snp("APag")) + Val(Snp("Pag")) + Val(Snp("Sdo"))
            If sss > 0 Then
                Impre.AddNew
                Impre("0") = Snp("Codigo")
                Impre("1") = APunto(Snp("SI"), gbSepDec)
                Impre("2") = APunto(Snp("Fac"), gbSepDec)
                Impre("3") = APunto(Snp("Deb"), gbSepDec)
                Impre("4") = APunto(Snp("APag"), gbSepDec)
                Impre("5") = APunto(Snp("Pag"), gbSepDec)
                Impre("6") = APunto(Snp("Sdo"), gbSepDec)
                Impre("7") = DateText1
                Impre("8") = DateText2
                Prov.Seek "=", Snp("Codigo")
                If Not Prov.NoMatch Then Impre("9") = Prov("Razon-Social")
                Impre("10") = "Movimiento Proveedores"
                Impre.Update
            End If
            Snp.MoveNext
        Loop
    End If
    
    If Check1.Value = 1 Then
        Set Qry = Nothing
        Set Snp = Nothing
        Set Qry = DB.QueryDefs("Pagos_directos")
        Qry!Fec1 = DateText1
        Qry!Fec2 = DateText2
        Set Snp = Qry.OpenRecordset()
        If Snp.RecordCount <> 0 Then
            Snp.MoveFirst
            Do Until Snp.EOF
                Impre.AddNew
                Impre("0") = 0
                Impre("1") = Format(0, "Fixed")
                Impre("2") = Format(0, "Fixed")
                Impre("3") = Format(0, "Fixed")
                Impre("4") = Format(Snp("Creditos"), "Fixed")   'a pagar
                Impre("5") = Format(Snp("Creditos"), "Fixed")   'pagado
                Impre("6") = Format(0, "Fixed")
                Impre("7") = DateText1
                Impre("8") = DateText2
                Impre("9") = Snp("Comprobante")
                Impre("10") = "Ordenes de Pago directas"   'esto es a los efectos de separar las OP directas
                Impre.Update
                
                Snp.MoveNext
            Loop
        End If
    End If
    
    Listado "InfPago", CrystalReport1
End Sub

Private Sub Limpio()
    BorroFechaL DateText1
    BorroFechaL DateText2
End Sub

Private Sub ValidoDatos()
    If Not IsDate(DateText1) Then
        EncontroVal = 1
        BorroFechaL DateText1
        DateText1.SetFocus
        Exit Sub
    End If
    If Not IsDate(DateText2) Then
        EncontroVal = 1
        BorroFechaL DateText2
        DateText2.SetFocus
        Exit Sub
    Else
        If DateValue(DateText2) < DateValue(DateText1) Then
            BorroFechaL DateText2
            EncontroVal = 1
            DateText2.SetFocus
            Exit Sub
        End If
    End If
End Sub

