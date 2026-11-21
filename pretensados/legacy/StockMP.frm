VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form StockMP 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Actualización de stock de Materiales"
   ClientHeight    =   7110
   ClientLeft      =   510
   ClientTop       =   420
   ClientWidth     =   7815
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
   HelpContextID   =   140
   Icon            =   "StockMP.frx":0000
   LinkTopic       =   "Form3"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7110
   ScaleWidth      =   7815
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdPrint 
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
      Height          =   495
      Left            =   6600
      Picture         =   "StockMP.frx":0A02
      Style           =   1  'Graphical
      TabIndex        =   16
      ToolTipText     =   "Imprimir"
      Top             =   120
      Width           =   690
   End
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   5160
      Picture         =   "StockMP.frx":1404
      Style           =   1  'Graphical
      TabIndex        =   15
      ToolTipText     =   "Grabar"
      Top             =   120
      Width           =   690
   End
   Begin VB.CommandButton Command1 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   5880
      Picture         =   "StockMP.frx":1485
      Style           =   1  'Graphical
      TabIndex        =   14
      ToolTipText     =   "Cancelar"
      Top             =   120
      Width           =   690
   End
   Begin VB.Frame Frame2 
      Height          =   900
      Left            =   240
      TabIndex        =   4
      Top             =   6000
      Width           =   7335
      Begin VB.TextBox Text1 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   4320
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   10
         Text            =   "Text1"
         Top             =   360
         Width           =   585
      End
      Begin VB.TextBox Text4 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   600
         MaxLength       =   100
         TabIndex        =   9
         Text            =   "Text4"
         Top             =   360
         Width           =   3735
      End
      Begin VB.TextBox Text3 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   120
         MaxLength       =   100
         TabIndex        =   8
         Text            =   "Text3"
         Top             =   360
         Width           =   495
      End
      Begin VB.CommandButton OKBut 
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
         Height          =   495
         Left            =   6000
         Picture         =   "StockMP.frx":178F
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Agrega el nuevo artículo"
         Top             =   240
         Width           =   570
      End
      Begin VB.CommandButton CancelBut 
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
         Height          =   495
         Left            =   6600
         Picture         =   "StockMP.frx":1825
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Descarta el nuevo artículo"
         Top             =   240
         Width           =   570
      End
      Begin VB.TextBox Text2 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   4920
         MaxLength       =   50
         TabIndex        =   1
         Text            =   "0"
         Top             =   360
         Width           =   825
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Unidad"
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
         Left            =   4320
         TabIndex        =   11
         Top             =   120
         Width           =   510
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "#"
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
         Left            =   240
         TabIndex        =   7
         Top             =   120
         Width           =   105
      End
      Begin VB.Label Label16 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Stock real"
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
         Left            =   4920
         TabIndex        =   6
         Top             =   120
         Width           =   720
      End
      Begin VB.Label Label13 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Material"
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
         TabIndex        =   5
         Top             =   120
         Width           =   555
      End
   End
   Begin MSDBGrid.DBGrid DBGrid1 
      Height          =   5175
      Left            =   240
      OleObjectBlob   =   "StockMP.frx":18C2
      TabIndex        =   0
      ToolTipText     =   "Detalle de existencias"
      Top             =   720
      Width           =   7335
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   0
      Top             =   120
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
      WindowShowRefreshBtn=   -1  'True
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   1080
      TabIndex        =   13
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
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha:"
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
      TabIndex        =   12
      Top             =   240
      Width           =   495
   End
End
Attribute VB_Name = "StockMP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Sto As Recordset
Dim Mov As Recordset
Dim Qry As QueryDef
Dim Snp As Recordset
Dim Impre As Recordset
Dim qImp As QueryDef
Dim sImp As Recordset


Dim Permiso As String
Private Sub ApagoFrame()
    Text3 = ""
    Text4 = ""
    Text2 = ""
    Text1 = ""
    Text4.Enabled = False
    Text2.Enabled = False
    OKBut.Enabled = False
    CancelBut.Enabled = False
End Sub

Private Sub LlenoGrid()
    Screen.MousePointer = 11
    mCols = 6
    mFils = -1
    Erase Matriz
    Set Snp = Nothing
    xCons = "Consulta Stock MP"
    Set Qry = DB.QueryDefs(xCons)
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils = Snp.RecordCount
        ReDim Matriz(mCols, mFils)
        For i = 0 To mFils - 1
            Matriz(0, i) = i + 1
            Matriz(1, i) = Snp("Codigo")
            Matriz(2, i) = Snp("Descripcion")
            Matriz(3, i) = Snp("IdUnidad")
            Matriz(4, i) = Snp("Cant")
            Matriz(5, i) = 0
            If i < mFils - 1 Then Snp.MoveNext
        Next i
    End If
    DBGrid1.Enabled = True
    DBGrid1.Refresh
    Screen.MousePointer = 0
End Sub

Private Sub PrendoFrame()
    Text4 = ""
    Text2 = ""
    Text1 = ""
    Text4.Enabled = True
    Text2.Enabled = True
    Text1.Enabled = True
    OKBut.Enabled = True
    CancelBut.Enabled = True
End Sub

Private Sub ValidoDatos()
    If Not IsNumeric(Text2) Then
        Text2.SetFocus
        EncontroVal = 1
        Exit Sub
    End If
End Sub

Private Sub CancelBut_Click()
    ApagoFrame
    Command1.SetFocus
End Sub


Private Sub cmdPrint_Click()
    If InStr(Permiso, "I") = 0 Then
        MsgBox "No tiene autorización para Imprimir", vbCritical
        Exit Sub
    End If
    
    IM.Execute "Delete * from IMPRESION"
    
    Set qImp = DB.QueryDefs("Consulta Stock MP")
    Set sImp = qImp.OpenRecordset(dbOpenSnapshot)
    If sImp.RecordCount > 0 Then
        sImp.MoveFirst
        Do Until sImp.EOF
            Impre.AddNew
            Impre(0) = Date
            Impre(1) = sImp("Codigo")
            Impre(2) = sImp("Descripcion")
            'Lo paso a punto porque sino el Crystal no lo reconoce
            Impre(5) = APunto(sImp("Cant"), gbSepDec)
            Impre(6) = APunto(sImp("Costo"), gbSepDec)
            'Impre(7) = CDbl((Impre(6))) * CDbl((Impre(5)))
            Impre(7) = APunto(CDbl(sImp("Costo")) * CDbl(sImp("Cant")), gbSepDec)
            Impre.Update
            sImp.MoveNext
        Loop
        Listado "StockMP", CrystalReport1
    End If
End Sub

Private Sub Command1_Click()
    Unload Me
End Sub

Private Sub Command3D1_Click()
    If InStr(Permiso, "M") = 0 Then
        MsgBox "No tiene autorización para Modificar", vbCritical
        Exit Sub
    End If
    
    For i = 0 To mFils - 1
        If CDbl(Matriz(5, i)) <> 0 Then     'Si hubo ajuste
            'Actualizo stock
            Sto.Seek "=", Matriz(1, i)
            If Sto.NoMatch Then
                Sto.AddNew
                Sto("Material") = Val(Matriz(1, i))
                Sto("IdUnidad") = Matriz(3, i)
                Sto("Cantidad") = CDbl(Matriz(4, i))
                Sto("Fecha") = DateText1
                Sto.Update
            Else
                Sto.Edit
                Sto("Cantidad") = CDbl(Matriz(4, i))
                If DateValue(DateText1) > DateValue(Sto("Fecha")) Then Sto("Fecha") = DateText1
                Sto.Update
            End If
            
            'Agrego el movimiento
            Mov.AddNew
            Mov("Material") = Matriz(1, i)
            Mov("IdUnidad") = Matriz(3, i)
            Mov("Cantidad") = Matriz(5, i)
            If IsDate(DateText1) Then Mov("Fecha") = DateText1
            Mov("Tipo_Mov") = "A"  'Ajuste
            Mov("Sentido") = IIf(CDbl(Matriz(5, i)) > 0, "E", "S")
            Mov.Update
        End If
    Next i
    Unload Me
End Sub


Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Not IsDate(DateText1) Then
            BorroFechaL DateText1
        Else
            Text3.SetFocus
        End If
    End If
End Sub


Private Sub DBGrid1_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
'    If ColIndex = 3 Then
'        If Not IsNumeric(DBGrid1.Columns(3).Value) Then
'            Cancel = True
'            MsgBox "Debe ingresar un valor numérico"
'        End If
'    End If
'    If ColIndex = 4 Then
'        If Not IsNumeric(DBGrid1.Columns(4).Value) Then
'            Cancel = True
'            MsgBox "Debe ingresar un valor numérico"
'        End If
'    End If
End Sub

Private Sub DBGrid1_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    LeoDatos ByVal RowBuf, StartLocation, ByVal ReadPriorRows
End Sub


Private Sub DBGrid1_UnboundWriteData(ByVal RowBuf As MSDBGrid.RowBuffer, WriteLocation As Variant)
    EscriboDatos ByVal RowBuf, WriteLocation
End Sub


Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Consultar", vbCritical
        Unload Me
    Else
        LlenoGrid
        DateText1.SetFocus
    End If
End Sub

Private Sub Form_Load()
    Set Sto = DB.OpenRecordset("STOCK_MP")
        Sto.Index = "Material"
    Set Mov = DB.OpenRecordset("STOCK_MP_MOV")
        
    Set Impre = IM.OpenRecordset("IMPRESION")
    Limpio
    Permiso = qPermisos(ByVal gbNivel, "MAT03")
    
End Sub

Private Sub Limpio()
    mFils = -1
    mCols = 6
    DateText1 = Date
    Erase Matriz
    DBGrid1.Enabled = False
    DBGrid1.Refresh
    ApagoFrame
End Sub

Private Sub OKBut_Click()
    EncontroVal = 0
    ValidoDatos
    If EncontroVal = 0 Then
        '----- Subo línea ------
        X = Val(Text3) - 1
        'Calculo el ajuste
        Matriz(5, X) = CDbl(Text2) - CDbl(Matriz(4, X))
        'Subo
        Matriz(4, X) = CDbl(Text2)
        '------------------------
        ApagoFrame
        DBGrid1.Refresh
        Text3.SetFocus
    End If
End Sub

Private Sub Picture1_Click()

End Sub

Function APuntoNO(Cadena)
    EnTexto = Cadena
    LongCad = Len(EnTexto)
    For lc = 1 To LongCad
        Pos = InStr(1, EnTexto, ",")
        If Pos > 0 Then
            EnTexto = Left(EnTexto, Pos - 1) & "." & Right(EnTexto, LongCad - Pos)
        End If
    Next lc
    APuntoNO = EnTexto
End Function


Private Sub Text2_GotFocus()
    Text2.SelStart = 0
    Text2.SelLength = Len(Text2)
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text2) Then
            If CDbl(Text2) > 0 Then OKBut.SetFocus
        Else
            Text2 = ""
        End If
    End If
End Sub


Private Sub Text3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Not IsNumeric(Text3) Then
            Text3 = ""
        Else
            If Val(Text3) <= 0 Then
                Text3 = ""
            Else
                X = Val(Text3) - 1
                If X >= mFils Then
                    Text3 = ""
                Else
                    PrendoFrame
                    Text4.Text = Matriz(2, X)
                    Text4.Tag = Matriz(1, X)
                    If CDbl(Matriz(4, X)) > 0 Then Text2 = Matriz(4, X)
                    If Matriz(3, X) <> "" Then Text1 = Matriz(3, X)
                    Text2.SetFocus
                End If
            End If
        End If
    End If
End Sub


