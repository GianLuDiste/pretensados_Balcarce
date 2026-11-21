VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form BusqRem 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consulta de Remitos"
   ClientHeight    =   6375
   ClientLeft      =   300
   ClientTop       =   1080
   ClientWidth     =   10125
   HelpContextID   =   120
   Icon            =   "BusqRem.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6375
   ScaleWidth      =   10125
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox Combo8 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   960
      Sorted          =   -1  'True
      TabIndex        =   0
      Text            =   "Combo8"
      ToolTipText     =   "<ENTER> = Todos"
      Top             =   240
      Width           =   4695
   End
   Begin MSDBGrid.DBGrid DBGrid1 
      Height          =   5055
      Left            =   240
      OleObjectBlob   =   "BusqRem.frx":058A
      TabIndex        =   3
      Top             =   1080
      Width           =   9615
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   6960
      TabIndex        =   1
      ToolTipText     =   "Rango de fechas a mostrar"
      Top             =   240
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
      Left            =   8760
      TabIndex        =   2
      ToolTipText     =   "Rango de fechas a mostrar"
      Top             =   240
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
      Left            =   5880
      TabIndex        =   7
      Top             =   240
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
      Left            =   8160
      TabIndex        =   6
      Top             =   240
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
      TabIndex        =   5
      Top             =   840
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
      Left            =   240
      TabIndex        =   4
      Top             =   240
      Width           =   525
   End
End
Attribute VB_Name = "BusqRem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Clte As Recordset
Dim Qry As QueryDef
Dim Snp As Recordset
Dim MatRem()
Dim mFilRem As Long
Dim mColRem As Long
Private Sub Limpio()
    BorroFechaL DateText1
    BorroFechaL DateText2
    Combo8.Clear: Combo8.Text = "": Combo8.Tag = ""
    mColRem = 7
    mFilRem = -1
    Erase MatRem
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
    LeoDatosM ByVal RowBuf, StartLocation, ByVal ReadPriorRows, MatRem, mFilRem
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
    mColRem = 7
    mFilRem = -1
    Erase MatRem
    Set Snp = Nothing
    xCons = "Consulta Remitos"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Clte = IIf(Combo8.Tag <> "", Combo8.Tag, "*")
    Qry!F1 = Trim(DateText1)
    Qry!F2 = Trim(DateText2)
    
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFilRem = Snp.RecordCount
        ReDim MatRem(mColRem, mFilRem)
        For i = 0 To mFilRem - 1
            MatRem(0, i) = Snp("Nro-Int")
            MatRem(1, i) = Snp("Fecha")
            MatRem(2, i) = Snp("Numero")
            MatRem(3, i) = Snp("Razon-Social")
            MatRem(4, i) = Snp("Bultos")
            MatRem(5, i) = Snp("Imp-Total")
            MatRem(6, i) = i
            If i < mFilRem - 1 Then Snp.MoveNext
        Next i
    End If
    DBGrid1.Enabled = True
    DBGrid1.Refresh
    Screen.MousePointer = 0
End Sub




Private Sub Form_Unload(Cancel As Integer)
    Erase MatRem
End Sub

