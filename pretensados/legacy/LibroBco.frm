VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form LibroBco 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Libro Banco"
   ClientHeight    =   2535
   ClientLeft      =   1095
   ClientTop       =   1485
   ClientWidth     =   6345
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
   HelpContextID   =   9550
   Icon            =   "LibroBco.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2535
   ScaleWidth      =   6345
   StartUpPosition =   2  'CenterScreen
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
      Height          =   615
      Left            =   2032
      Picture         =   "LibroBco.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1560
      Width           =   1095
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
      Height          =   615
      Left            =   3217
      Picture         =   "LibroBco.frx":0E44
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1560
      Width           =   1095
   End
   Begin VB.ComboBox Combo12 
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
      TabIndex        =   0
      Text            =   "Combo12"
      Top             =   360
      Width           =   4215
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   1665
      TabIndex        =   1
      ToolTipText     =   "Rango de fechas a mostrar"
      Top             =   840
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
      Left            =   4560
      TabIndex        =   2
      ToolTipText     =   "Rango de fechas a mostrar"
      Top             =   840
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
      PrintFileLinesPerPage=   60
      WindowShowRefreshBtn=   -1  'True
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Hasta fecha"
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
      Left            =   3465
      TabIndex        =   7
      Top             =   840
      Width           =   870
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Desde fecha"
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
      Left            =   600
      TabIndex        =   6
      Top             =   840
      Width           =   915
   End
   Begin VB.Label Label4 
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
      Left            =   585
      TabIndex        =   5
      Top             =   360
      Width           =   465
   End
End
Attribute VB_Name = "LibroBco"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Bco As Recordset
Dim Qry As QueryDef
Dim Snp As Recordset
Dim Qry2 As QueryDef
Dim Snp2 As Recordset
Dim Impre As Recordset

Dim Permiso As String
Private Sub Combo12_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo12, "Bancos", "Descripcion", "Codigo", 2, "", Bco
        If Combo12.Tag <> "" Then DateText1.SetFocus
    End If
End Sub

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
    Combo12.SetFocus
End Sub

Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateText1) Then
            DateText2.SetFocus
        Else
            BorroFechaL DateText1
        End If
    End If
End Sub

Private Sub DateText2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateText2) Then
            If DateValue(DateText2) < DateValue(DateText1) Then
                BorroFechaL DateText2
            Else
                Command3D1.SetFocus
            End If
        Else
            BorroFechaL DateText2
        End If
    End If
End Sub

Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Cosultar", vbCritical
        Unload Me
    Else
        Combo12.SetFocus
    End If
End Sub

Private Sub Form_Load()
    Set Bco = DB.OpenRecordset("BANCOS")
    Set Impre = IM.OpenRecordset("IMPRESION")
    Set Qry = DB.QueryDefs("LIBRO BANCO")
    Limpio
    Permiso = qPermisos(ByVal gbNivel, "FAC24")
End Sub

Private Sub Imprimo()
    IM.Execute "DELETE * FROM IMPRESION"
    acum = 0
    Qry!Bco = Combo12.Tag
    Qry!F1 = DateText1
    Qry!F2 = DateText2
    Set Snp = Qry.OpenRecordset()
    If Snp.RecordCount <> 0 Then
        Snp.MoveLast: Snp.MoveFirst
        acum = Snp("SI")
        For i = 1 To Snp.RecordCount
            Impre.AddNew
            Impre("0") = Snp("Banco")
            Impre("1") = Combo12.Text
            Impre("2") = Snp("Fecha")
            Impre("3") = Snp("Comprobante")
            Impre("4") = Snp("Descripcion")
            Impre("5") = APunto(Snp("Ent"), gbSepDec)
            Impre("6") = APunto(Snp("Sal"), gbSepDec)
            Impre("7") = Snp("Numero")
            Impre("8") = Snp("Det-Banco")
            Impre("10") = IIf(IsNull(Snp("SI")), "0.00", APunto(Snp("SI"), gbSepDec))
            Impre("11") = DateText1
            Impre("12") = DateText2
            acum = acum + Snp("Ent") - Snp("Sal")
            Impre("13") = APunto(acum, gbSepDec)
            Impre.Update
            If i <> Snp.RecordCount Then Snp.MoveNext
        Next i
        Listado "LibroBco", CrystalReport1
        Exit Sub
    Else
        Set Qry2 = DB.QueryDefs("Saldo Bancos")
        Qry2!Bco = Combo12.Tag
        Qry2!F1 = DateText1
        Set Snp2 = Qry2.OpenRecordset()
        If Snp2.RecordCount > 0 Then
            Snp2.MoveFirst
            MsgBox "Saldo al " & DateText1 & "  :  $ " & ADecimal(gbSepDec, Snp2("SIni"))
        Else
            MsgBox "No hubo movimientos", 64
        End If
    End If
End Sub

Private Sub Limpio()
    Combo12.Text = ""
    Combo12.Clear
    Combo12.Tag = ""
    BorroFechaL DateText1
    BorroFechaL DateText2
End Sub

Private Sub ValidoDatos()
    Valido Me, Bco, "Descripcion", Combo12.Text, "Codigo", Combo12
    If EncontroVal = 1 Then
        Combo12.Text = ""
        Combo12.SetFocus
        Exit Sub
    End If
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

