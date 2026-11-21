VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form ResBco 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Resumen Bancario"
   ClientHeight    =   7620
   ClientLeft      =   1095
   ClientTop       =   1485
   ClientWidth     =   11355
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
   Icon            =   "ResBco.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7620
   ScaleWidth      =   11355
   StartUpPosition =   2  'CenterScreen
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
      Left            =   8760
      Picture         =   "ResBco.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   6720
      Width           =   975
   End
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
      Left            =   9840
      Picture         =   "ResBco.frx":0E44
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   6720
      Width           =   975
   End
   Begin VB.Frame Frame1 
      Height          =   855
      Left            =   4200
      TabIndex        =   7
      Top             =   6600
      Width           =   2655
      Begin VB.Label Label3 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "[ 0 ] = No       [ 1 ] = Sí"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Left            =   240
         TabIndex        =   8
         Top             =   360
         Width           =   2205
      End
   End
   Begin MSDBGrid.DBGrid DBGrid1 
      Height          =   5775
      Left            =   240
      OleObjectBlob   =   "ResBco.frx":13CE
      TabIndex        =   6
      ToolTipText     =   "Seleccionar en la columna S/N"
      Top             =   720
      Width           =   10935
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
      Left            =   1477
      Sorted          =   -1  'True
      TabIndex        =   0
      Text            =   "Combo12"
      Top             =   240
      Width           =   4215
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   6982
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
   Begin MSMask.MaskEdBox DateText2 
      Height          =   300
      Left            =   9397
      TabIndex        =   5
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
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   0
      Top             =   0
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
      Left            =   8302
      TabIndex        =   3
      Top             =   240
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
      Left            =   5917
      TabIndex        =   2
      Top             =   240
      Width           =   915
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Banco"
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
      Left            =   862
      TabIndex        =   1
      Top             =   240
      Width           =   465
   End
End
Attribute VB_Name = "ResBco"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Bco As Recordset
Dim Qry As QueryDef
Dim Snp As Recordset
Dim Qry2 As QueryDef
Dim Snp2 As Recordset
Dim Impre As Recordset

Dim Permiso As String
Private Sub LlenoGrid()
    Screen.MousePointer = 11
    mCols = 9
    mFils = -1
    Erase Matriz
    Set Snp = Nothing
    Set Qry = DB.QueryDefs("RESUMEN BANCO")
    Qry!Bco = Combo12.Tag
    Qry!F1 = DateText1
    Qry!F2 = DateText2
  
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils = Snp.RecordCount
        ReDim Matriz(mCols, mFils)
        For i = 0 To mFils - 1
            Matriz(0, i) = i + 1
            Matriz(1, i) = Snp("Fecha")
            Matriz(2, i) = Snp("Comprobante")
            Matriz(3, i) = Snp("Descripcion")
            Matriz(5, i) = Snp("Ent")
            Matriz(6, i) = Snp("Sal")
            Matriz(7, i) = Snp("Numero")
            Matriz(8, i) = Snp("Det-Banco")
            If i < mFils - 1 Then Snp.MoveNext
        Next i
    Else
        Set Qry2 = DB.QueryDefs("Saldo Bancos")
        Qry2!Bco = Combo12.Tag
        Qry2!F1 = DateText1
        Set Snp2 = Qry2.OpenRecordset()
        If Snp2.RecordCount > 0 Then
            Snp2.MoveFirst
            MsgBox "Saldo al " & DateText1 & "  :  $ " & Format(Snp2("SumaDeImporte"), "###,###,###.00")
        Else
            MsgBox "No hubo movimientos", 64
        End If
    End If
    DBGrid1.Enabled = True
    DBGrid1.Refresh
    Screen.MousePointer = 0
End Sub

Private Sub Combo12_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo12, "Bancos", "Descripcion", "Codigo", 2, "", Bco
        If Combo12.Tag <> "" Then DateText1.SetFocus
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
                'Command3D1.SetFocus
                LlenoGrid
            End If
        Else
            BorroFechaL DateText2
        End If
    End If
End Sub

Private Sub DBGrid1_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
    If ColIndex = 4 Then
        If Not IsNumeric(DBGrid1.Columns(4).Value) Then
            Cancel = True
            MsgBox "Debe ingresar 0 o 1"
        Else
            If Val(DBGrid1.Columns(4).Value) < 0 Or Val(DBGrid1.Columns(4).Value) > 1 Then
                Cancel = True
                MsgBox "Debe ingresar 0 o 1"
            End If
        End If
    End If
End Sub

Private Sub DBGrid1_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    LeoDatos ByVal RowBuf, StartLocation, ByVal ReadPriorRows
End Sub


Private Sub DBGrid1_UnboundWriteData(ByVal RowBuf As MSDBGrid.RowBuffer, WriteLocation As Variant)
    EscriboDatos ByVal RowBuf, WriteLocation
End Sub

Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Cosultar", vbCritical
        Unload Me
    Else
        Combo12.SetFocus
    End If
End Sub

Private Sub Form_Load()
    Set Bco = DB.OpenRecordset("BANCOS")
    Set Impre = IM.OpenRecordset("IMPRESION")
    Limpio
    Permiso = qPermisos(ByVal gbNivel, "FAC25")
End Sub

Private Sub Imprimo()
    IM.Execute "DELETE * FROM IMPRESION"
    
    'Saldo inicial
    Set Qry2 = DB.QueryDefs("Saldo Bancos")
    Qry2!Bco = Combo12.Tag
    Qry2!F1 = DateText1
    Set Snp2 = Qry2.OpenRecordset()
    If Snp2.RecordCount > 0 Then
        Snp2.MoveFirst
        acum = IIf(IsNull(Snp2("SIni")), 0, Snp2("SIni"))
    Else
        acum = 0
    End If
    SIni = acum
    'Movimientos
    If mFils > 0 Then
        For i = 0 To mFils - 1
            If Matriz(4, i) = 1 Then
                Impre.AddNew
                Impre("0") = Combo12.Tag
                Impre("1") = Combo12.Text
                Impre("2") = Matriz(1, i)
                Impre("3") = Matriz(2, i)
                Impre("4") = Matriz(3, i)
                Impre("5") = Matriz(5, i)
                Impre("6") = Matriz(6, i)
                Impre("7") = Matriz(7, i)
                Impre("8") = Matriz(8, i)
                Impre("10") = SIni
                Impre("11") = DateText1
                Impre("12") = DateText2
                acum = acum + CDbl(Matriz(5, i)) - CDbl(Matriz(6, i))
                Impre("13") = APunto(acum, gbSepDec)
                Impre.Update
            End If
        Next i
        Listado "ResBco", CrystalReport1
        Exit Sub
    Else
        If acum > 0 Then
            MsgBox "Saldo al " & DateText1 & "  :  $ " & ADecimal(gbSepDec, acum)
        Else
            MsgBox "No hubo movimientos", 64
        End If
    End If
End Sub

Private Sub Limpio()
    mCols = 9
    mFils = -1
    Erase Matriz
    DBGrid1.Enabled = False
    DBGrid1.Refresh
    
    Combo12.Text = ""
    Combo12.Clear
    Combo12.Tag = ""
    BorroFechaL DateText1
    BorroFechaL DateText2
End Sub

Private Sub ValidoDatos()
    Valido Me, Bco, "Descripcion", Combo12.Text, "Codigo", Combo12
    If EncontroVal = 1 Then
        Combo12.Text = ""
        Combo12.SetFocus
        Exit Sub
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

