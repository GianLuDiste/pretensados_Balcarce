VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form BusqObra 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consulta de Obras"
   ClientHeight    =   6375
   ClientLeft      =   300
   ClientTop       =   1080
   ClientWidth     =   10335
   HelpContextID   =   120
   Icon            =   "BusqObra.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6375
   ScaleWidth      =   10335
   StartUpPosition =   2  'CenterScreen
   Begin VB.OptionButton Option1 
      Caption         =   "&Todas"
      Height          =   255
      Index           =   2
      Left            =   4080
      TabIndex        =   2
      Top             =   240
      Width           =   1455
   End
   Begin VB.OptionButton Option1 
      Caption         =   "&Finalizadas"
      Height          =   255
      Index           =   1
      Left            =   2640
      TabIndex        =   1
      Top             =   240
      Width           =   2055
   End
   Begin VB.OptionButton Option1 
      Caption         =   "&Iniciadas"
      Height          =   255
      Index           =   0
      Left            =   1320
      TabIndex        =   0
      Top             =   240
      Width           =   1215
   End
   Begin MSDBGrid.DBGrid DBGrid1 
      Height          =   5175
      Left            =   240
      OleObjectBlob   =   "BusqObra.frx":058A
      TabIndex        =   5
      Top             =   960
      Width           =   9855
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   7200
      TabIndex        =   3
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
      TabIndex        =   4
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
      Caption         =   "Iniciadas entre el"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   5880
      TabIndex        =   9
      Top             =   240
      Width           =   1200
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "y el"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   8400
      TabIndex        =   8
      Top             =   240
      Width           =   240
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
      TabIndex        =   7
      Top             =   720
      Width           =   2280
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
      TabIndex        =   6
      Top             =   240
      Width           =   540
   End
End
Attribute VB_Name = "BusqObra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Qry As QueryDef
Dim Snp As Recordset
Dim MatrizOb()
Dim mFilsOb As Long
Dim mColsOb As Long
Private Sub Limpiar()
    BorroFechaL DateText1
    BorroFechaL DateText2
    Option1(0).Value = False
    Option1(1).Value = False
    Option1(2).Value = False
    mColsOb = 7
    mFilsOb = -1
    Erase MatrizOb
    DBGrid1.Enabled = False
    DBGrid1.Refresh
End Sub


Private Sub ValidarDatos()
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
    If Option1(0).Value = False And Option1(1).Value = False And Option1(2).Value = False Then
        Option1(2).Value = True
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
                ValidarDatos
                If EncontroVal = 0 Then LlenarGrid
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
    LeoDatosM ByVal RowBuf, StartLocation, ByVal ReadPriorRows, MatrizOb, mFilsOb
End Sub


Private Sub Form_Activate()
    DateText1.SetFocus
End Sub

Private Sub Form_Load()
     Limpiar
End Sub

Sub LlenarGrid()
    Screen.MousePointer = 11
    mColsOb = 6
    mFilsOb = -1
    Erase MatrizOb
    Set Snp = Nothing
    xCons = "Consulta de Obras"
    Set Qry = DB.QueryDefs(xCons)
    Qry!F1 = Trim(DateText1)
    Qry!F2 = Trim(DateText2)
    If Option1(0).Value = True Then Es = "I"
    If Option1(1).Value = True Then Es = "F"
    If Option1(2).Value = True Then Es = "*"
    Qry!Es = Es
    
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFilsOb = Snp.RecordCount
        ReDim MatrizOb(mColsOb, mFilsOb)
        For i = 0 To mFilsOb - 1
            MatrizOb(0, i) = Snp("IdObra")
            MatrizOb(1, i) = Snp("Fecha_Inicio")
            MatrizOb(2, i) = Snp("Fecha_Fin")
            MatrizOb(3, i) = Snp("Descripcion")
            MatrizOb(4, i) = Snp("Estado")
            MatrizOb(5, i) = i
            If i < mFilsOb - 1 Then Snp.MoveNext
        Next i
    End If
    DBGrid1.Enabled = True
    DBGrid1.Refresh
    Screen.MousePointer = 0
End Sub




Private Sub Form_Unload(Cancel As Integer)
    Erase MatrizOb
End Sub

Private Sub Option1_Click(Index As Integer)
    DateText1.SetFocus
End Sub


