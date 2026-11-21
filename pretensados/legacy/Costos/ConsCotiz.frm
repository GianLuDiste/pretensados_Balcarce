VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form ConsCotiz 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consulta de Cotizaciones"
   ClientHeight    =   7320
   ClientLeft      =   300
   ClientTop       =   1080
   ClientWidth     =   10125
   HelpContextID   =   120
   Icon            =   "ConsCotiz.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7320
   ScaleWidth      =   10125
   StartUpPosition =   2  'CenterScreen
   Begin MSDBGrid.DBGrid DBGrid1 
      Height          =   5055
      Left            =   240
      OleObjectBlob   =   "ConsCotiz.frx":058A
      TabIndex        =   11
      Top             =   1920
      Width           =   9615
   End
   Begin VB.Frame Frame1 
      Height          =   1455
      Left            =   240
      TabIndex        =   13
      Top             =   120
      Width           =   9615
      Begin VB.CommandButton Command2 
         Height          =   495
         Left            =   8760
         Picture         =   "ConsCotiz.frx":1768
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Imprimir"
         Top             =   720
         Width           =   495
      End
      Begin VB.CommandButton Command1 
         Height          =   495
         Left            =   8160
         Picture         =   "ConsCotiz.frx":216A
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Consultar"
         Top             =   720
         Width           =   495
      End
      Begin VB.Frame Frame2 
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         Height          =   615
         Left            =   2520
         TabIndex        =   17
         Top             =   720
         Width           =   5655
         Begin VB.OptionButton Option6 
            Caption         =   "&Referente pedido de precios"
            Height          =   255
            Left            =   2400
            TabIndex        =   8
            Top             =   240
            Width           =   3135
         End
         Begin VB.OptionButton Option5 
            Caption         =   "&Todas"
            Height          =   255
            Left            =   0
            TabIndex        =   3
            Top             =   0
            Width           =   855
         End
         Begin VB.OptionButton Option4 
            Caption         =   "&No adjudicada"
            Height          =   255
            Left            =   960
            TabIndex        =   7
            Top             =   240
            Width           =   1455
         End
         Begin VB.OptionButton Option3 
            Caption         =   "A&djudicada total"
            Height          =   255
            Left            =   4080
            TabIndex        =   6
            Top             =   0
            Width           =   1575
         End
         Begin VB.OptionButton Option2 
            Caption         =   "&Adjudicada parcial"
            Height          =   255
            Left            =   2400
            TabIndex        =   5
            Top             =   0
            Width           =   1935
         End
         Begin VB.OptionButton Option1 
            Caption         =   "&Pendiente"
            Height          =   255
            Left            =   960
            TabIndex        =   4
            Top             =   0
            Width           =   1095
         End
      End
      Begin VB.ComboBox Combo8 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1320
         Sorted          =   -1  'True
         TabIndex        =   0
         Text            =   "Combo8"
         ToolTipText     =   "<ENTER> = Todos"
         Top             =   240
         Width           =   7935
      End
      Begin MSMask.MaskEdBox DateText1 
         Height          =   300
         Left            =   1320
         TabIndex        =   1
         ToolTipText     =   "Rango de fechas a mostrar"
         Top             =   600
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
         Left            =   1320
         TabIndex        =   2
         ToolTipText     =   "Rango de fechas a mostrar"
         Top             =   960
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
      Begin VB.Label Label26 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   240
         TabIndex        =   16
         Top             =   240
         Width           =   480
      End
      Begin VB.Label Label3 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Hasta"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   240
         TabIndex        =   15
         Top             =   960
         Width           =   420
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Desde fecha"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   240
         TabIndex        =   14
         Top             =   600
         Width           =   915
      End
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   8400
      Top             =   960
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
      Caption         =   "< Doble click para seleccionar >"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   240
      TabIndex        =   12
      Top             =   1680
      Width           =   2280
   End
End
Attribute VB_Name = "ConsCotiz"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Impre As Recordset
Dim Clte As Recordset
Dim Qry As QueryDef
Dim Snp As Recordset
Dim MatCot()
Dim mFilCot As Long
Dim mColCot As Long

Dim Permiso As String
Private Sub Imprimir()
    Screen.MousePointer = 11
    IM.Execute "Delete * from IMPRESION"
    Set Impre = IM.OpenRecordset("IMPRESION")
    
    Set Snp = Nothing
    xCons = "Costo_Produccion_xComputo"
    
    If Option1.Value = True Then Estado = "PD"
    If Option2.Value = True Then Estado = "AP"
    If Option3.Value = True Then Estado = "AT"
    If Option4.Value = True Then Estado = "NA"
    If Option6.Value = True Then Estado = "RP"
    If Option5.Value = True Then Estado = "*"

    Screen.MousePointer = 11
    
    Set Snp = Nothing
    xCons = "Consulta_Cotizaciones"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Clte = IIf(Combo8.Tag <> "", Combo8.Tag, "*")
    Qry!Fd = DateText1
    Qry!Fh = DateText2
    Qry!St = Estado
    
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveFirst
        Do Until Snp.EOF
            Select Case Snp("IdStatus")
                Case "PD"
                    Estado = "Pendiente"
                Case "AP"
                    Estado = "Adj.parcial"
                Case "AT"
                    Estado = "Adj.total"
                Case "NA"
                    Estado = "No adjudicada"
                Case "RP"
                    Estado = "Ref. Ped. Prc."
            End Select
        
            Impre.AddNew
            Impre("0") = DateText1.Text & " al " & DateText2.Text
            Impre("1") = Snp("Nro_Cotizacion") & " / " & Snp("Version")
            Impre("2") = Snp("Fecha")
            Impre("3") = Snp("Razon-Social")
            Impre("4") = Estado
            Impre("5") = APunto(Snp("Imp_Total"))
            Impre.Update

            Snp.MoveNext
        Loop
        Screen.MousePointer = 0
      
        Listado "\Costos\InfCotiz", CrystalReport1
    End If
End Sub

Private Sub Limpio()
    DateText1 = Date
    DateText2 = Date
    Combo8.Clear: Combo8.Text = "": Combo8.Tag = ""
    Text1 = ""
    mColCot = 7
    mFilCot = -1
    Erase MatCot
    DBGrid1.Enabled = False
    DBGrid1.Refresh
End Sub


Private Sub ValidoDatos()
    If Combo8 <> "(Todos)" Then
        Call Valido(Me, "Clientes", "Razon-Social", Combo8.Text, "Codigo", Combo8)
        If EncontroVal = 1 Then
            Combo8.Text = ""
            Combo8.Tag = ""
            Combo8.Clear
            Combo8.SetFocus
            Exit Sub
        End If
    End If
    If Not IsDate(DateText1) Then
        EncontroVal = 1
        DateText1.SetFocus
        Exit Sub
    End If
    If Not IsDate(DateText2) Then
        EncontroVal = 1
        DateText2.SetFocus
        Exit Sub
    Else
        If DateValue(DateText2) < DateValue(DateText1) Then
            EncontroVal = 1
            DateText2 = Date
            DateText2.SetFocus
            Exit Sub
        End If
    End If
End Sub








Private Sub Combo8_GotFocus()
    Call Foco(Combo8)
End Sub


Private Sub Combo8_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo8 <> "" Then
            Call BCombo(Me, Combo8, "Clientes", "Razon-Social", "Codigo", 2, "", Clte) '<<<
            If Combo8.Tag <> "" Then DateText1.SetFocus
        Else
            Combo8 = "(Todos)"
            Combo8.Tag = ""
            DateText1.SetFocus
        End If
    End If
End Sub





Private Sub Command1_Click()
    EncontroVal = 0
    ValidoDatos
    If EncontroVal = 0 Then LlenoGrid
End Sub

Private Sub Command2_Click()
'    If InStr(Permiso, "I") = 0 Then
'        MsgBox "No tiene autorización para Imprimir", vbCritical
'        Exit Sub
'    End If
    
    Imprimir
End Sub

Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateText1) Then
            DateText2.SetFocus
        Else
            DateText1 = Date
        End If
    End If
End Sub


Private Sub DateText2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateText2) Then
            If DateValue(DateText2) < DateValue(DateText1) Then
                DateText2 = Date
            Else
                Command1.SetFocus
            End If
        Else
            DateText2 = Date
        End If
    End If
End Sub


Private Sub DBGrid1_DblClick()
    If DBGrid1.Row >= 0 Then
        gCtz = DBGrid1.Columns(0).Value
        gVer = DBGrid1.Columns(1).Value
        Unload Me
    End If
End Sub

Private Sub DBGrid1_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    Call LeoDatosM(ByVal RowBuf, StartLocation, ByVal ReadPriorRows, MatCot, mFilCot)
End Sub


Private Sub Form_Activate()
'    If InStr(Permiso, "C") = 0 Then
'        MsgBox "No tiene autorización para Consultar", vbCritical
'        Unload Me
'    Else
        Combo8.SetFocus
'    End If
End Sub

Private Sub Form_Load()
    Limpio
    Set Clte = DB.OpenRecordset("Clientes")
    Set Impre = IM.OpenRecordset("Impresion")
    
   ' Permiso = qPermisos(ByVal gbNivel, "FAC15")
End Sub

Sub LlenoGrid()
    If Option1.Value = True Then Estado = "PD"
    If Option2.Value = True Then Estado = "AP"
    If Option3.Value = True Then Estado = "AT"
    If Option4.Value = True Then Estado = "NA"
    If Option6.Value = True Then Estado = "RP"
    If Option5.Value = True Then Estado = "*"

    Screen.MousePointer = 11
    TotFac = 0
    mColCot = 7
    mFilCot = -1
    Erase MatCot
    Set Snp = Nothing
    xCons = "Consulta_Cotizaciones"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Clte = IIf(Combo8.Tag <> "", Combo8.Tag, "*")
    Qry!Fd = DateText1
    Qry!Fh = DateText2
    Qry!St = Estado
    
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFilCot = Snp.RecordCount
        ReDim MatCot(mColCot, mFilCot)
        For i = 0 To mFilCot - 1
            Select Case Snp("IdStatus")
                Case "PD"
                    Estado = "Pendiente"
                Case "AP"
                    Estado = "Adj.parcial"
                Case "AT"
                    Estado = "Adj.total"
                Case "NA"
                    Estado = "No adjudicada"
                Case "RP"
                    Estado = "Ref. Ped. Prc."
            End Select
        
            MatCot(0, i) = Snp("Nro_Cotizacion")
            MatCot(1, i) = Snp("Version")
            MatCot(2, i) = Snp("Fecha")
            MatCot(3, i) = Snp("Razon-Social")
            MatCot(5, i) = Estado
            MatCot(4, i) = APunto(Snp("Imp_Total"))
            MatCot(6, i) = i
            If i < mFilCot - 1 Then Snp.MoveNext
        Next i
    End If
    DBGrid1.Enabled = True
    DBGrid1.Refresh
    Screen.MousePointer = 0
End Sub




Private Sub Form_Unload(Cancel As Integer)
    Erase MatCot
End Sub

