VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form BusqOC 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consulta de Ordenes de Compra"
   ClientHeight    =   6375
   ClientLeft      =   300
   ClientTop       =   1080
   ClientWidth     =   10335
   HelpContextID   =   120
   Icon            =   "BusqOC.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6375
   ScaleWidth      =   10335
   StartUpPosition =   2  'CenterScreen
   Begin VB.OptionButton Option1 
      Caption         =   "&Todas"
      Height          =   255
      Index           =   3
      Left            =   8400
      TabIndex        =   3
      Top             =   240
      Width           =   1215
   End
   Begin VB.OptionButton Option1 
      Caption         =   "&Entregadas totalmente"
      Height          =   255
      Index           =   2
      Left            =   5880
      TabIndex        =   2
      Top             =   240
      Width           =   2175
   End
   Begin VB.OptionButton Option1 
      Caption         =   "Par&cialmente entregadas"
      Height          =   255
      Index           =   1
      Left            =   3120
      TabIndex        =   1
      Top             =   240
      Width           =   2055
   End
   Begin VB.OptionButton Option1 
      Caption         =   "&Pendientes"
      Height          =   255
      Index           =   0
      Left            =   1320
      TabIndex        =   0
      Top             =   240
      Width           =   1215
   End
   Begin VB.ComboBox Combo8 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1080
      Sorted          =   -1  'True
      TabIndex        =   4
      Text            =   "Combo8"
      ToolTipText     =   "<ENTER> = Todos"
      Top             =   600
      Width           =   4695
   End
   Begin MSDBGrid.DBGrid DBGrid1 
      Height          =   4695
      Left            =   240
      OleObjectBlob   =   "BusqOC.frx":058A
      TabIndex        =   7
      Top             =   1440
      Width           =   9855
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   7080
      TabIndex        =   5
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
      Left            =   8880
      TabIndex        =   6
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
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Desde fecha:"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   6000
      TabIndex        =   12
      Top             =   600
      Width           =   960
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Hasta:"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   8280
      TabIndex        =   11
      Top             =   600
      Width           =   465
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
      TabIndex        =   10
      Top             =   1200
      Width           =   2280
   End
   Begin VB.Label Label26 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente:"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   360
      TabIndex        =   9
      Top             =   600
      Width           =   525
   End
   Begin VB.Label Label20 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Estado:"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   360
      TabIndex        =   8
      Top             =   240
      Width           =   540
   End
End
Attribute VB_Name = "BusqOC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Clte As Recordset
Dim Qry As QueryDef
Dim Snp As Recordset
Dim MatrizOC()
Dim mFilsOC As Long
Dim mColsOC As Long
Private Sub Limpio()
    BorroFechaL DateText1
    BorroFechaL DateText2
    Option1(0).Value = False
    Option1(1).Value = False
    Option1(2).Value = False
    Option1(3).Value = True
    Combo8.Clear: Combo8.Text = "": Combo8.Tag = ""
    mColsOC = 9
    mFilsOC = -1
    Erase MatrizOC
    DBGrid1.Enabled = False
    DBGrid1.Refresh
End Sub


Private Sub ValidoDatos()
    If Combo8 <> "(Todos)" Then
        Valido Me, Clte, "Razon-Social", Combo8.Text, "Codigo", Combo8
        If EncontroVal = 1 Then
            Combo8.Text = ""
            Combo8.Tag = ""
            Combo8.Clear
            Combo8.SetFocus
            Exit Sub
        End If
    End If
    If Not IsDate(DateText1) Then
        BorroFechaL DateText1
        EncontroVal = 1
        DateText1.SetFocus
        Exit Sub
    End If
    If Not IsDate(DateText2) Then
        BorroFechaL DateText2
        EncontroVal = 1
        DateText2.SetFocus
        Exit Sub
    Else
        If DateValue(DateText2) < DateValue(DateText1) Then
            EncontroVal = 1
            BorroFechaL DateText2
            DateText2.SetFocus
            Exit Sub
        End If
    End If
    If Option1(0).Value = False And Option1(1).Value = False And Option1(2).Value = False And Option1(3).Value = False Then
        Option1(3).Value = True
    End If
End Sub

Private Sub Combo8_GotFocus()
    Foco Combo8
End Sub


Private Sub Combo8_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo8 <> "" Then
            BCombo Me, Combo8, "Clientes", "Razon-Social", "Codigo", 2, "", Clte
            If Combo8.Tag <> "" Then DateText1.SetFocus
        Else
            Combo8 = "(Todos)"
            Combo8.Tag = ""
            DateText1.SetFocus
        End If
    End If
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
                EncontroVal = 0
                ValidoDatos
                If EncontroVal = 0 Then LlenoGrid
            End If
        Else
            BorroFechaL DateText2
        End If
    End If
End Sub


Private Sub DBGrid1_DblClick()
    If DBGrid1.Row >= 0 Then
        gOC = DBGrid1.Columns(0).Value
        Unload Me
    End If
End Sub

Private Sub DBGrid1_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    LeoDatosM ByVal RowBuf, StartLocation, ByVal ReadPriorRows, MatrizOC, mFilsOC
End Sub


Private Sub Form_Activate()
    Combo8.SetFocus
End Sub

Private Sub Form_Load()
    Limpio
    Set Clte = DB.OpenRecordset("Clientes")
End Sub

Sub LlenoGrid()
    Screen.MousePointer = 11
    mColsOC = 9
    mFilsOC = -1
    Erase MatrizOC
    Set Snp = Nothing
    xCons = "Consulta de OC"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Clte = IIf(Combo8.Tag <> "", Combo8.Tag, "*")
    Qry!F1 = Trim(DateText1)
    Qry!F2 = Trim(DateText2)
    If Option1(0).Value = True Then Es = "P"
    If Option1(1).Value = True Then Es = "EP"
    If Option1(2).Value = True Then Es = "ET"
    If Option1(3).Value = True Then Es = "*"
    Qry!Est = Es
    
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFilsOC = Snp.RecordCount
        ReDim MatrizOC(mColsOC, mFilsOC)
        For i = 0 To mFilsOC - 1
            MatrizOC(0, i) = Snp("Nro-Int")
            MatrizOC(1, i) = Snp("Fecha")
            MatrizOC(2, i) = Snp("Numero")
            MatrizOC(3, i) = Snp("Razon-Social")
            MatrizOC(4, i) = Snp("Descripcion")
            MatrizOC(5, i) = Snp("Fec-Ent")
            MatrizOC(6, i) = Snp("Imp-Total")
            Select Case Snp("Estado")
                Case "P"
                    MatrizOC(7, i) = "Pdte."
                Case "EP"
                    MatrizOC(7, i) = "Parcial"
                Case "ET"
                    MatrizOC(7, i) = "Total"
            End Select
            MatrizOC(8, i) = i
            If i < mFilsOC - 1 Then Snp.MoveNext
        Next i
    End If
    DBGrid1.Enabled = True
    DBGrid1.Refresh
    Screen.MousePointer = 0
End Sub




Private Sub Form_Unload(Cancel As Integer)
    Erase MatrizOC
End Sub

Private Sub Option1_Click(Index As Integer)
    If Combo8.Visible = True Then Combo8.SetFocus
End Sub


