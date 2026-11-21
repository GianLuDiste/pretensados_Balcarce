VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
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
   Begin VB.ComboBox Combo8 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1440
      Sorted          =   -1  'True
      TabIndex        =   0
      Text            =   "Combo8"
      ToolTipText     =   "<ENTER> = Todos"
      Top             =   240
      Width           =   8535
   End
   Begin MSDBGrid.DBGrid DBGrid1 
      Height          =   4695
      Left            =   240
      OleObjectBlob   =   "BusqOC.frx":0442
      TabIndex        =   3
      Top             =   1440
      Width           =   9855
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   1440
      TabIndex        =   1
      ToolTipText     =   "Rango de fechas a mostrar"
      Top             =   720
      Width           =   1215
      _ExtentX        =   2143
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
      Mask            =   "##/##/####"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox DateText2 
      Height          =   300
      Left            =   3600
      TabIndex        =   2
      ToolTipText     =   "Rango de fechas a mostrar"
      Top             =   720
      Width           =   1215
      _ExtentX        =   2143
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
      Mask            =   "##/##/####"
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
      Left            =   360
      TabIndex        =   6
      Top             =   720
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
      Left            =   3000
      TabIndex        =   5
      Top             =   720
      Width           =   465
   End
   Begin VB.Label Label26 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Proveedor"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   360
      TabIndex        =   4
      Top             =   240
      Width           =   735
   End
End
Attribute VB_Name = "BusqOC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Prov As Recordset
Dim Qry As QueryDef
Dim Snp As Recordset
Dim MatrizOC()
Dim mFilsOC As Long
Dim mColsOC As Long
Private Sub Limpiar()
    Combo8.Clear: Combo8.Text = "": Combo8.Tag = ""
    mColsOC = 9
    mFilsOC = -1
    Erase MatrizOC
    DBGrid1.Enabled = False
    DBGrid1.Refresh
End Sub


Private Sub ValidarDatos()
    If Combo8 <> "(Todos)" Then
        Valido Me, "Proveedores", "Razon-Social", Combo8.Text, "Codigo", Combo8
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
            BCombo Me, Combo8, "Proveedores", "Razon-Social", "Codigo", 2, "", Prov '<<
            If Combo8.Tag <> "" Then DateText1.SetFocus
        Else
            Combo8 = "(Todos)"
            Combo8.Tag = ""
            DateText1.SetFocus
        End If
    End If
End Sub


Private Sub DateText1_GotFocus()
    With DateText1
        .SelStart = 0
        .SelLength = 10
    End With
End Sub

Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateText1) Then
            DateText2.SetFocus
        Else
            DateText1.Mask = "": DateText1.Text = "": DateText1.Mask = "##/##/####"
        End If
    End If
End Sub


Private Sub DateText2_GotFocus()
    With DateText2
        .SelStart = 0
        .SelLength = 10
    End With
End Sub

Private Sub DateText2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateText2) Then
            If DateValue(DateText2) < DateValue(DateText1) Then
                DateText2.Mask = "": DateText2.Text = "": DateText2.Mask = "##/##/####"
            Else
                EncontroVal = 0
                ValidarDatos
                If EncontroVal = 0 Then LlenarGrid
            End If
        Else
            DateText2.Mask = "": DateText2.Text = "": DateText2.Mask = "##/##/####"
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
    Limpiar
    Set Prov = DB.OpenRecordset("Proveedores")
End Sub

Sub LlenarGrid()
    Screen.MousePointer = 11
    mColsOC = 9
    mFilsOC = -1
    Erase MatrizOC
    Set Snp = Nothing
    xCons = "Consulta_OC"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Prv = IIf(Combo8.Tag <> "", Combo8.Tag, "*")
    Qry!F1 = Trim(DateText1)
    Qry!F2 = Trim(DateText2)
    
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFilsOC = Snp.RecordCount
        ReDim MatrizOC(mColsOC, mFilsOC)
        For i = 0 To mFilsOC - 1
            MatrizOC(0, i) = Snp("IdEmpresa") & ";" & Snp("IdSucursal")
            MatrizOC(1, i) = Snp("GrupoCbte")
            MatrizOC(2, i) = Snp("NroCbte")
            MatrizOC(3, i) = Snp("Razon-Social")
            MatrizOC(4, i) = Snp("Fecha")
            MatrizOC(5, i) = Format(Snp("Importe_total_OC"), "Fixed")
            MatrizOC(6, i) = Format(Snp("Importe_Total_IVA"), "Fixed")
            MatrizOC(7, i) = Format(Snp("Total_Neto"), "Fixed")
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



