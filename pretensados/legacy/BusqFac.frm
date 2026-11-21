VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form BusqFac 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consulta de Facturas"
   ClientHeight    =   7320
   ClientLeft      =   300
   ClientTop       =   1080
   ClientWidth     =   10125
   HelpContextID   =   120
   Icon            =   "BusqFac.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7320
   ScaleWidth      =   10125
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "&Imprimir"
      Height          =   975
      Left            =   8640
      Picture         =   "BusqFac.frx":058A
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   240
      Width           =   1215
   End
   Begin VB.TextBox Text1 
      Alignment       =   1  'Right Justify
      ForeColor       =   &H00008000&
      Height          =   285
      Left            =   7920
      TabIndex        =   13
      Text            =   "Text1"
      Top             =   6840
      Width           =   1815
   End
   Begin MSDBGrid.DBGrid DBGrid1 
      Height          =   5055
      Left            =   240
      OleObjectBlob   =   "BusqFac.frx":09CC
      TabIndex        =   5
      Top             =   1680
      Width           =   9615
   End
   Begin VB.Frame Frame1 
      Height          =   1095
      Left            =   240
      TabIndex        =   7
      Top             =   120
      Width           =   8295
      Begin VB.ComboBox Combo2 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   2640
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   600
         Width           =   855
      End
      Begin VB.ComboBox Combo1 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   960
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   600
         Width           =   855
      End
      Begin VB.ComboBox Combo8 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   960
         Sorted          =   -1  'True
         TabIndex        =   0
         Text            =   "Combo8"
         ToolTipText     =   "<ENTER> = Todos"
         Top             =   240
         Width           =   7095
      End
      Begin MSMask.MaskEdBox DateText1 
         Height          =   300
         Left            =   5040
         TabIndex        =   3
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
         Left            =   6960
         TabIndex        =   4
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
      Begin VB.Label Label5 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   2160
         TabIndex        =   12
         Top             =   600
         Width           =   315
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Cbte."
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   240
         TabIndex        =   11
         Top             =   600
         Width           =   375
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
         TabIndex        =   10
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
         Left            =   6360
         TabIndex        =   9
         Top             =   600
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
         Left            =   3960
         TabIndex        =   8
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
   End
   Begin VB.Label Label6 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Total Facturado:"
      ForeColor       =   &H00004000&
      Height          =   195
      Left            =   6600
      TabIndex        =   14
      Top             =   6840
      Width           =   1170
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
      TabIndex        =   6
      Top             =   1440
      Width           =   2280
   End
End
Attribute VB_Name = "BusqFac"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Impre As Recordset
Dim Clte As Recordset
Dim Qry As QueryDef
Dim Snp As Recordset
Dim MatFac()
Dim mFilFac As Long
Dim mColFac As Long

Dim Permiso As String
Private Sub Imprimo()
    IM.Execute "DELETE * FROM IMPRESION"
    Set Snp = Nothing
    Set Impre = IM.OpenRecordset("IMPRESION")
    xCons = "Consulta Facturas"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Clte = IIf(Combo8.Tag <> "", Combo8.Tag, "*")
    Qry!Cbte = Trim(Combo1.Text)
    Qry!Le = Trim(Combo2.Text)
    Qry!F1 = Trim(DateText1)
    Qry!F2 = Trim(DateText2)
    
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveFirst
        Do Until Snp.EOF
            Impre.AddNew
            Impre("0") = DateText1
            Impre("1") = DateText2
            Impre("2") = Combo1
            Impre("3") = Combo2
            Impre("4") = Format(Snp("Sucursal"), "0000") & "-" & Format(Snp("Nro-Fac"), "00000000")
            Impre("5") = Snp("Nro-Int")
            Impre("6") = Snp("Fecha")
            Impre("7") = Snp("Fecha-Vto")
            Impre("8") = Snp("Razon-Social")
            Impre("9") = Snp("Importe-Neto")
            Impre.Update
            Snp.MoveNext
        Loop
    End If
    Listado "InfFacEm", CrystalReport1
End Sub

Private Sub Limpio()
    BorroFechaL DateText1
    BorroFechaL DateText2
    Combo8.Clear: Combo8.Text = "": Combo8.Tag = ""
    Text1 = ""
    mColFac = 7
    mFilFac = -1
    Erase MatFac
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
    If Combo1.ListIndex = -1 Then
        EncontroVal = 1
        Combo1.SetFocus
        Exit Sub
    End If
    If Combo2.ListIndex = -1 Then
        EncontroVal = 1
        Combo2.SetFocus
        Exit Sub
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

Private Sub Combo1_GotFocus()
    Foco Combo1
End Sub


Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo1.ListIndex >= 0 Then
            Combo2.SetFocus
        End If
    End If
End Sub


Private Sub Combo2_GotFocus()
    Foco Combo2
End Sub


Private Sub Combo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo2.ListIndex >= 0 Then
            DateText1.SetFocus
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
            If Combo8.Tag <> "" Then Combo1.SetFocus
        Else
            Combo8 = "(Todos)"
            Combo8.Tag = ""
            Combo1.SetFocus
        End If
    End If
End Sub


Private Sub Command1_Click()
    If InStr(Permiso, "I") = 0 Then
        MsgBox "No tiene autorización para Imprimir", vbCritical
        Exit Sub
    End If
    
    If IsDate(DateText2) Then
        If DateValue(DateText2) < DateValue(DateText1) Then
            BorroFechaL DateText2
        Else
            EncontroVal = 0
            ValidoDatos
            If EncontroVal = 0 Then Imprimo
        End If
    Else
        BorroFechaL DateText2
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
    LeoDatosM ByVal RowBuf, StartLocation, ByVal ReadPriorRows, MatFac, mFilFac
End Sub


Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Consultar", vbCritical
        Unload Me
    Else
        Combo8.SetFocus
    End If
End Sub

Private Sub Form_Load()
    Limpio
    Set Clte = DB.OpenRecordset("Clientes")
    Combo1.AddItem "FA": Combo1.AddItem "NC": Combo1.AddItem "ND"
    Combo2.AddItem "A": Combo2.AddItem "B": Combo2.AddItem "X"
    
    Permiso = qPermisos(ByVal gbNivel, "FAC15")
End Sub

Sub LlenoGrid()
    Screen.MousePointer = 11
    TotFac = 0
    mColFac = 7
    mFilFac = -1
    Erase MatFac
    Set Snp = Nothing
    xCons = "Consulta Facturas"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Clte = IIf(Combo8.Tag <> "", Combo8.Tag, "*")
    Qry!Cbte = Trim(Combo1.Text)
    Qry!Le = Trim(Combo2.Text)
    Qry!F1 = Trim(DateText1)
    Qry!F2 = Trim(DateText2)
    
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFilFac = Snp.RecordCount
        ReDim MatFac(mColFac, mFilFac)
        For i = 0 To mFilFac - 1
            MatFac(0, i) = Snp("Nro-Int")
            MatFac(1, i) = Snp("Fecha")
            MatFac(2, i) = Snp("Fecha-Vto")
            MatFac(3, i) = Format(Snp("Sucursal"), "0000") & "-" & Format(Snp("Nro-Fac"), "00000000")
            MatFac(4, i) = Snp("Razon-Social")
            MatFac(5, i) = Snp("Importe-Neto")
            MatFac(6, i) = i
            TotFac = TotFac + Snp("Importe-Neto")
            If i < mFilFac - 1 Then Snp.MoveNext
        Next i
    End If
    DBGrid1.Enabled = True
    DBGrid1.Refresh
    Text1 = Format(TotFac, "Currency")
    Screen.MousePointer = 0
End Sub




Private Sub Form_Unload(Cancel As Integer)
    Erase MatFac
End Sub

