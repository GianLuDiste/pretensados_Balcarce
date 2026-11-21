VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form ResMesFA 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Resumen Mensual"
   ClientHeight    =   2415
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
   Icon            =   "ResMesFA.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2415
   ScaleWidth      =   6060
   StartUpPosition =   2  'CenterScreen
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
      Height          =   780
      Left            =   3083
      Picture         =   "ResMesFA.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1440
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
      Height          =   780
      Left            =   2003
      Picture         =   "ResMesFA.frx":09CC
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1440
      Width           =   975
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
      Height          =   315
      Left            =   1403
      Style           =   2  'Dropdown List
      TabIndex        =   1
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
      TabIndex        =   0
      Text            =   "Text1"
      Top             =   600
      Width           =   975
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
      TabIndex        =   2
      Top             =   600
      Width           =   570
   End
End
Attribute VB_Name = "ResMesFA"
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
        MsgBox "No tiene autorización para Cosultar", vbCritical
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
    Permiso = qPermisos(ByVal gbNivel, "FAC30")
End Sub

Private Sub Imprimo()
    IM.Execute "DELETE * FROM IMPRESION"
    
    Set Qry = DB.QueryDefs("Resumen Mensual x FA")
    Qry!Me = Combo1.Tag
    Qry!An = Text1
    Set Snp = Qry.OpenRecordset()
    If Snp.RecordCount <> 0 Then
        Snp.MoveFirst
        Do Until Snp.EOF
            Impre.AddNew
            Impre("0") = Snp("Doc") & " " & Snp("Letra") & " " & Format(Snp("Sucursal"), "0000") & "-" & Format(Snp("Nro-Fac"), "00000000")
            Impre("1") = Snp("Facturas.Fecha")
            Impre("2") = Snp("Razon-Social")
            Impre("3") = IIf(IsNull(Snp("Identificacion")), Snp("Detalle"), Snp("Identificacion"))
            Impre("4") = Snp("Cantidad")
            Impre("5") = Snp("Numero")
            Impre("6") = Snp("Remitos.Fecha")
            Impre("7") = IIf(IsNull(Snp("Importe-Neto")), 0, APunto(Snp("Importe-Neto"), gbSepDec))
            Impre("8") = IIf(IsNull(Snp("SubTotIt")), 0, APunto(Snp("SubTotIt"), gbSepDec))
            Impre("9") = "Resúmen - " & Combo1.Text & " " & Text1
            Impre("10") = IIf(IsNull(Snp("Porc-Iva")), 0, APunto(Snp("Porc-Iva"), gbSepDec))
            Impre("11") = IIf(IsNull(Snp("ItIva")), 0, APunto(Snp("ItIva"), gbSepDec))
            Impre("12") = IIf(IsNull(Snp("TotIt")), 0, APunto(Snp("TotIt"), gbSepDec))
            Impre.Update
            Snp.MoveNext
        Loop
    End If
    Listado "ResMesFA", CrystalReport1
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


