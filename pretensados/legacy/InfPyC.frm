VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form InfPyC 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Pagos y Cobranzas del mes"
   ClientHeight    =   2115
   ClientLeft      =   1785
   ClientTop       =   3570
   ClientWidth     =   6060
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
   Icon            =   "InfPyC.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2115
   ScaleWidth      =   6060
   StartUpPosition =   2  'CenterScreen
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
      Height          =   315
      Left            =   1403
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   600
      Width           =   2895
   End
   Begin VB.TextBox Text1 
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
      Left            =   4403
      MaxLength       =   4
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   600
      Width           =   975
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
      Left            =   3083
      Picture         =   "InfPyC.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1245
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
      Height          =   615
      Left            =   2003
      Picture         =   "InfPyC.frx":09CC
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   1245
      Width           =   975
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
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Período"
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
      Left            =   683
      TabIndex        =   4
      Top             =   600
      Width           =   570
   End
End
Attribute VB_Name = "InfPyC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Qry As QueryDef
Dim Snp As Recordset
Dim Impre As Recordset

Dim Permiso As String

Private Sub Combo1_GotFocus()
    Foco Combo1
End Sub


Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo1.ListIndex >= 0 Then
            Combo1.Tag = Combo1.ListIndex + 1
            Text1.SetFocus
        End If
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
    Combo1.SetFocus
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
    Set Prov = DB.OpenRecordset("PROVEEDORES")
        Prov.Index = "Codigo"
    Set Impre = IM.OpenRecordset("IMPRESION")
    Combo1.AddItem "Enero": Combo1.AddItem "Febrero": Combo1.AddItem "Marzo": Combo1.AddItem "Abril"
    Combo1.AddItem "Mayo": Combo1.AddItem "Junio": Combo1.AddItem "Julio": Combo1.AddItem "Agosto"
    Combo1.AddItem "Septiembre": Combo1.AddItem "Octubre": Combo1.AddItem "Noviembre": Combo1.AddItem "Diciembre"
    Limpio
    
    Permiso = qPermisos(ByVal gbNivel, "PRV19")
End Sub

Private Sub Imprimo()
    IM.Execute "DELETE * FROM IMPRESION"
    
    Set Qry = DB.QueryDefs("Total Cobranza del Mes")
    Qry!Me = Combo1.Tag
    Qry!An = Text1
    Set Snp = Qry.OpenRecordset()
    If Snp.RecordCount <> 0 Then
        Snp.MoveFirst
        CA = IIf(IsNull(Snp("CancA")), 0, Snp("CancA"))
        CB = IIf(IsNull(Snp("CancB")), 0, Snp("CancB"))
        CX = IIf(IsNull(Snp("CancX")), 0, Snp("CancX"))
        'TotC = Val(CA) + Val(CB) + Val(CX)
        TotC = Val(CA) + Val(CB)
        TotX = Val(CX)
        If IsNull(TotC) Then TotC = 0
        TotCobMes = TotC / 1.21
    Else
        TotCobMes = 0
    End If
    Set Snp = Nothing
    
    Set Qry = DB.QueryDefs("OP del Mes")
    Qry!Me = Combo1.Tag
    Qry!An = Text1
    Set Snp = Qry.OpenRecordset()
    If Snp.RecordCount <> 0 Then
        Snp.MoveFirst
        Do Until Snp.EOF
            Impre.AddNew
            Impre("0") = IIf(Snp("Nro-OP") = "", 0, Snp("Nro-OP"))
            Impre("1") = Snp("Fecha")
            Impre("2") = Snp("Razon-Social")
            Impre("3") = APunto(Snp("CancA"), gbSepDec)
            Impre("4") = APunto(Snp("CancB"), gbSepDec)
            Impre("5") = APunto(Snp("CancC"), gbSepDec)
            Impre("6") = APunto(Snp("Inv"), gbSepDec)
            Impre("9") = APunto(Snp("IsIva"), gbSepDec)
            Impre("10") = APunto(Snp("IIva"), gbSepDec)
            Impre("7") = Trim(Combo1.Text) & " " & Text1
            Impre("8") = APunto(TotCobMes, gbSepDec)
            Impre("11") = APunto(TotX, gbSepDec)
            Impre.Update
            Snp.MoveNext
        Loop
    End If
    Listado "InfPyC", CrystalReport1
End Sub

Private Sub Limpio()
    Combo1.ListIndex = Month(Date) - 1
    Text1 = Year(Date)
End Sub

Private Sub ValidoDatos()
    If Combo1.ListIndex < 0 Then
        EncontroVal = 1
        Combo1.SetFocus
        Exit Sub
    Else
        Combo1.Tag = Combo1.ListIndex + 1
    End If
    If Not IsNumeric(Text1) Then
        EncontroVal = 1
        Text1.SetFocus
        Exit Sub
    Else
        If Len(Text1) <> 4 Then
            EncontroVal = 1
            Text1.SetFocus
            Exit Sub
        End If
    End If
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text1) Then
            Text1 = Format(Text1, "0000")
            Command3D1.SetFocus
        Else
            Text1 = Year(Date)
        End If
    End If
End Sub


