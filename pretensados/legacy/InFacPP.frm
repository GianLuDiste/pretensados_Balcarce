VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form InFacPP 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Informe de facturas pdtes. de pago"
   ClientHeight    =   2745
   ClientLeft      =   1095
   ClientTop       =   1485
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
   HelpContextID   =   9550
   Icon            =   "InFacPP.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2745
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
      Height          =   615
      Left            =   3083
      Picture         =   "InFacPP.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1800
      Width           =   1095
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
      Left            =   1883
      Picture         =   "InFacPP.frx":09CC
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1800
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
      Left            =   1470
      Sorted          =   -1  'True
      TabIndex        =   0
      Text            =   "Combo12"
      Top             =   600
      Width           =   3975
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   3120
      TabIndex        =   1
      ToolTipText     =   "Rango de fechas a mostrar"
      Top             =   1080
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
   Begin VB.Label Label1 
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
      Left            =   2040
      TabIndex        =   5
      Top             =   1080
      Width           =   870
   End
   Begin VB.Label Label4 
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
      Left            =   615
      TabIndex        =   2
      Top             =   600
      Width           =   735
   End
End
Attribute VB_Name = "InFacPP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Prov As Recordset
Dim Qry As QueryDef
Dim Snp As Recordset
Dim Qry2 As QueryDef
Dim Snp2 As Recordset
Dim Impre As Recordset

Dim Permiso As String
Private Sub Combo12_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo12 <> "" Then
            BCombo Me, Combo12, "Proveedores", "Razon-Social", "Codigo", 2, "", Prov
            If Combo12.Tag <> "" Then DateText1.SetFocus
        Else
            Combo12 = "(Todos)"
            Combo12.Tag = "*"
            DateText1.SetFocus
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
    Combo12.SetFocus
End Sub

Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateText1) Then
            Command3D1.SetFocus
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
    Combo12.SetFocus
End Sub

Private Sub Form_Load()
    Set Prov = DB.OpenRecordset("PROVEEDORES")
    Limpio
    Permiso = qPermisos(ByVal gbNivel, "PRV13")
End Sub

Private Sub Imprimo()
    IM.Execute "DELETE * FROM IMPRESION"
    Set Impre = IM.OpenRecordset("IMPRESION")
    Set Qry = DB.QueryDefs("Facturas Pdtes Prv")
    Qry!Prov = Combo12.Tag
    Qry!FV = DateText1
    Set Snp = Qry.OpenRecordset()
    If Snp.RecordCount <> 0 Then
        Snp.MoveFirst
        Do Until Snp.EOF
            Impre.AddNew
            Impre("0") = Snp("Proveedor")
            Impre("1") = Left(Snp("Razon-Social"), 50)
            Impre("2") = Snp("Fecha")
            Impre("3") = Snp("Nro-Int")
            Impre("4") = Snp("Doc")
            Impre("5") = Trim(Snp("Letra")) & " " & Format(Snp("Sucursal"), "0000") & "-" & Format(Snp("Nro-Fac"), "00000000")
            Impre("6") = APunto(Snp("Importe-Neto"), gbSepDec)
            '12/11/02   -   Le saco el Abs por si es NC
            'Impre("7") = Format(Abs(Snp("Sdo")), "Fixed")
            Impre("7") = APunto(Format(Snp("Sdo"), "Fixed"), gbSepDec)
            Impre("8") = Snp("D")
            Impre("9") = DateText1
            Impre.Update
            Snp.MoveNext
        Loop
        Listado "InFacPP", CrystalReport1
        Exit Sub
    Else
        MsgBox "No hay documentos pendientes", 64
    End If
End Sub

Private Sub Limpio()
    Combo12.Text = ""
    Combo12.Clear
    Combo12.Tag = ""
    BorroFechaL DateText1
End Sub

Private Sub ValidoDatos()
    If Combo12 <> "(Todos)" Then
        Valido Me, Prov, "Razon-Social", Combo12.Text, "Codigo", Combo12
        If EncontroVal = 1 Then
            Combo12.Text = ""
            Combo12.SetFocus
            Exit Sub
        End If
    Else
        Combo12.Tag = "*"
    End If
End Sub

