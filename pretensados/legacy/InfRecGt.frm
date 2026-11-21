VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form InfRecGt 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   " Recupero de Gastos"
   ClientHeight    =   1845
   ClientLeft      =   1785
   ClientTop       =   3570
   ClientWidth     =   5670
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
   Icon            =   "InfRecGt.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   1845
   ScaleWidth      =   5670
   StartUpPosition =   1  'CenterOwner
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
      Left            =   4200
      Picture         =   "InfRecGt.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   518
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
      Left            =   3120
      Picture         =   "InfRecGt.frx":09CC
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   518
      Width           =   975
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   1560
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
      Left            =   1560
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
      Left            =   480
      TabIndex        =   2
      Top             =   975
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
      Left            =   480
      TabIndex        =   3
      Top             =   615
      Width           =   915
   End
End
Attribute VB_Name = "InfRecGt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Qry As QueryDef
Dim Snp As Recordset
Dim Qry2 As QueryDef
Dim Snp2 As Recordset

Dim Impre As Recordset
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
        MsgBox "No tiene autorización para Cosultar", vbCritical
        Unload Me
    Else
        DateText1.SetFocus
    End If
End Sub

Private Sub Form_Load()
    Set Impre = IM.OpenRecordset("IMPRESION")
    Limpio
    Permiso = qPermisos(ByVal gbNivel, "FAC26")         '???
End Sub

Private Sub Imprimo()
    IM.Execute "DELETE * FROM IMPRESION"
    
    Set Qry = DB.QueryDefs("Produccion del Periodo")
    Qry!Fd = DateText1
    Qry!Fh = DateText2
    Set Snp = Qry.OpenRecordset()
    If Snp.RecordCount <> 0 Then
        Snp.MoveFirst
        Do Until Snp.EOF
            Impre.AddNew
            Impre("0") = DateText1
            Impre("1") = DateText2
            Impre("2") = Snp("PrimeroDeDescripcion")    'Tipo de artículo
            'Impre("3") = Costo M.O. unitario
            'Impre("4") = Costo Gas unitario
            Impre("5") = Snp("Identificacion")  'Articulo
            Impre("6") = IIf(IsNull(Snp("CT")), 0, Snp("CT"))    'Cantidad total producida en el período
            'Impre("7") = Total Mano de Obra
            'Impre("8") = Total Gas
            Impre("9") = IIf(IsNull(Snp("PrimeroDeGGrales_xUni_Porc_Base")), 0, APunto(Snp("PrimeroDeGGrales_xUni_Porc_Base"), gbSepDec)) '% gastos generales (sobre subtotal)
            'Impre("10") =  Total G.G.
            Impre("11") = IIf(IsNull(Snp("PrimeroDeAmort_xUni_Base")), 0, APunto(Snp("PrimeroDeAmort_xUni_Base"), gbSepDec)) 'Amortización x unidad
            Impre("12") = IIf(IsNull(Snp("Amort")), 0, APunto(Snp("Amort"), gbSepDec)) 'Amortización total
            
            'Calculo costo M.O.
            Set Snp2 = Nothing
            Set Qry2 = Nothing
            
            TotalMO = 0
            MOUnit = 0
            Set Qry2 = DB.QueryDefs("Subtotal_MO")
            Qry2!Art = Snp("Articulo")
            Set Snp2 = Qry2.OpenRecordset()
            If Snp2.RecordCount <> 0 Then
                Snp2.MoveFirst
                MOUnit = Snp2("SubT")
                Do Until Snp2.EOF
                    TotalMO = TotalMO + Snp2("SubT")
                    Snp2.MoveNext
                Loop
            End If
            TotalMO = TotalMO * Snp("CT")
            Impre("3") = MOUnit
            Impre("7") = APunto(TotalMO, gbSepDec)
                        
            'Calculo costo Gas
            Set Snp2 = Nothing
            Set Qry2 = Nothing
            
            TotalGas = 0
            GasUnit = 0
            Set Qry2 = DB.QueryDefs("Subtotal_Gas")
            Qry2!Art = Snp("Articulo")
            Set Snp2 = Qry2.OpenRecordset()
            If Snp2.RecordCount <> 0 Then
                Snp2.MoveFirst
                GasUnit = Snp2("SubT")
                Do Until Snp2.EOF
                    TotalGas = TotalGas + Snp2("SubT")
                    Snp2.MoveNext
                Loop
            End If
            TotalGas = TotalGas * Snp("CT")
            Impre("4") = APunto(GasUnit, gbSepDec)
            Impre("8") = APunto(TotalGas, gbSepDec)
                        
            'Ahora calculo el subtotal de insumos para este artículo
            'para calcular los gastos generales
            Set Snp2 = Nothing
            Set Qry2 = Nothing
            
            TotalGG = 0
            
            Set Qry2 = DB.QueryDefs("Subtotal_Insumos")
            Qry2!Art = Snp("Articulo")
            Set Snp2 = Qry2.OpenRecordset()
            If Snp2.RecordCount <> 0 Then
                Snp2.MoveFirst
                Do Until Snp2.EOF
                    TotalGG = TotalGG + Snp2("SubT")
                    Snp2.MoveNext
                Loop
            End If
            TotalGG = TotalGG * Val(Impre("9")) / 100 'Calculo %
            TotalGG = TotalGG * Snp("CT")
            Impre("10") = APunto(TotalGG, gbSepDec)
            
            Impre.Update
            Snp.MoveNext
        Loop
    End If
    Listado "InfRecGt", CrystalReport1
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

