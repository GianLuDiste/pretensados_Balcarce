VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form InfCCP 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Informe de Cta. Cte. Proveedores"
   ClientHeight    =   2565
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
   Icon            =   "InfCCP.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2565
   ScaleWidth      =   6345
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
      Left            =   3225
      Picture         =   "InfCCP.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   1680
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
      Left            =   2025
      Picture         =   "InfCCP.frx":09CC
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1680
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
      Left            =   1680
      Sorted          =   -1  'True
      TabIndex        =   0
      Text            =   "Combo12"
      Top             =   480
      Width           =   3975
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   1665
      TabIndex        =   6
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
   Begin MSMask.MaskEdBox DateText2 
      Height          =   300
      Left            =   4560
      TabIndex        =   7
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
      TabIndex        =   3
      Top             =   1080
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
      TabIndex        =   2
      Top             =   1080
      Width           =   915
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
      Left            =   585
      TabIndex        =   1
      Top             =   480
      Width           =   735
   End
End
Attribute VB_Name = "InfCCP"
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
        'BCombo(Me, Combo12, "Proveedores", "Razon-Social", "Codigo", 2, "", Prov)
        'If Combo12.Tag <> "" Then DateText1.SetFocus
        
        '26/07/03
        If Combo12.Text <> "" Then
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
        MsgBox "No tiene autorización para Consultar", vbCritical
        Unload Me
    End If

    Combo12.SetFocus
End Sub

Private Sub Form_Load()
    Set Prov = DB.OpenRecordset("PROVEEDORES")
    Set Impre = IM.OpenRecordset("IMPRESION")
    Set Qry = DB.QueryDefs("CTA CTE PROVEEDORES")
    Limpio
    Permiso = qPermisos(ByVal gbNivel, "PRV12")
End Sub

Private Sub Imprimo()
    parc = 0
    acum = 0
    IM.Execute "DELETE * FROM IMPRESION"

    '26/07/03
    'Se agregó la opción (Todos) para todos los proveedores
    PrvAnt = 0
    Qry!Prov = Combo12.Tag
    Qry!Fec1 = DateText1
    Qry!Fec2 = DateText2
    Set Snp = Qry.OpenRecordset()
    If Snp.RecordCount <> 0 Then
        Snp.MoveLast: Snp.MoveFirst
        For i = 1 To Snp.RecordCount
            '   Se cambió al agregar (Todos)
            'If i = 1 Then acum = IIf(Snp("SIni") <> "", Snp("SIni"), 0)
            If PrvAnt <> Snp("Proveedor") Then
                acum = IIf(Snp("SIni") <> "", Snp("SIni"), 0)
                PrvAnt = Snp("Proveedor")
            End If
            acum = acum + Snp("Creditos") - Snp("Debitos")
            Impre.AddNew
            Impre("0") = Snp("Proveedor")
            Impre("1") = Snp("Razon-Social")
            Impre("2") = Snp("Fecha")
            Impre("3") = Snp("Doc")
            Impre("4") = Trim(Snp("Letra")) & " " & Format(Snp("Sucursal"), "0000") & "-" & Format(Snp("Nro-Fac"), "00000000")
            Impre("5") = Snp("Nro-Deuda")
            Impre("6") = APunto(Snp("Debitos"), gbSepDec)
            Impre("7") = APunto(Snp("Creditos"), gbSepDec)
            Impre("8") = APunto(Snp("Importe"), gbSepDec)
            Impre("9") = APunto(Snp("Saldo"), gbSepDec)
            Impre("10") = IIf(IsNull(Snp("SIni")), "0.00", APunto(Format(Snp("SIni"), "Fixed"), gbSepDec))
            Impre("11") = DateText1
            Impre("12") = DateText2
            acum = Format(acum, "Fixed")
            Impre("13") = APunto(acum, gbSepDec)
            Impre.Update
            If i <> Snp.RecordCount Then Snp.MoveNext
        Next i
        Listado "InfCCP", CrystalReport1
        Exit Sub
    Else
        Set Qry2 = DB.QueryDefs("Sdo Prv Inicial")
        Qry2!Prov = Combo12.Tag
        Qry2!Fec1 = DateText1
        Set Snp2 = Qry2.OpenRecordset()
        If Snp2.RecordCount > 0 Then
            Snp2.MoveFirst
            MsgBox "Saldo al " & DateText1 & "  :  $ " & Format(Snp2("SumaDeImporte"), "###,###,###.00")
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
    If Combo12.Text <> "(Todos)" Then
        Valido Me, Prov, "Razon-Social", Combo12.Text, "Codigo", Combo12
        If EncontroVal = 1 Then
            Combo12.Text = ""
            Combo12.SetFocus
            Exit Sub
        End If
    Else
        Combo12.Tag = "*"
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



