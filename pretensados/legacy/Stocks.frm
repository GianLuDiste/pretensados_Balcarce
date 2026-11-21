VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form Stocks 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Ajustes de Stocks"
   ClientHeight    =   7200
   ClientLeft      =   510
   ClientTop       =   420
   ClientWidth     =   9570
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
   Icon            =   "Stocks.frx":0000
   LinkTopic       =   "Form3"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7200
   ScaleWidth      =   9570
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
      Left            =   8280
      Picture         =   "Stocks.frx":0A02
      Style           =   1  'Graphical
      TabIndex        =   18
      ToolTipText     =   "Imprimir"
      Top             =   120
      Width           =   690
   End
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   6840
      Picture         =   "Stocks.frx":1404
      Style           =   1  'Graphical
      TabIndex        =   17
      ToolTipText     =   "Grabar"
      Top             =   120
      Width           =   690
   End
   Begin VB.CommandButton Command1 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   7560
      Picture         =   "Stocks.frx":1485
      Style           =   1  'Graphical
      TabIndex        =   16
      ToolTipText     =   "Cancelar"
      Top             =   120
      Width           =   690
   End
   Begin VB.Frame Frame2 
      Height          =   900
      Left            =   240
      TabIndex        =   5
      Top             =   6000
      Width           =   9015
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
         Left            =   8160
         Picture         =   "Stocks.frx":178F
         Style           =   1  'Graphical
         TabIndex        =   15
         ToolTipText     =   "Cancelar"
         Top             =   240
         Width           =   570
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
         Left            =   7560
         Picture         =   "Stocks.frx":3B61
         Style           =   1  'Graphical
         TabIndex        =   14
         ToolTipText     =   "Aceptar"
         Top             =   240
         Width           =   570
      End
      Begin VB.TextBox Text5 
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
         Left            =   6720
         MaxLength       =   50
         TabIndex        =   4
         Text            =   "0"
         Top             =   360
         Width           =   705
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
         Left            =   840
         MaxLength       =   100
         TabIndex        =   11
         Text            =   "Text4"
         Top             =   360
         Width           =   4335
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
         Left            =   240
         MaxLength       =   100
         TabIndex        =   10
         Text            =   "Text3"
         Top             =   360
         Width           =   495
      End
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
         Left            =   5280
         MaxLength       =   50
         TabIndex        =   2
         Text            =   "0"
         Top             =   360
         Width           =   705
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
         Left            =   6000
         MaxLength       =   50
         TabIndex        =   3
         Text            =   "0"
         Top             =   360
         Width           =   705
      End
      Begin VB.Label Label3 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "St. Estiba"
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
         Left            =   6720
         TabIndex        =   13
         Top             =   120
         Width           =   675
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
         Left            =   480
         TabIndex        =   9
         Top             =   120
         Width           =   105
      End
      Begin VB.Label Label16 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "St. Actual"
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
         Left            =   6000
         TabIndex        =   8
         Top             =   120
         Width           =   690
      End
      Begin VB.Label Label15 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "St. Inicial"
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
         Left            =   5280
         TabIndex        =   7
         Top             =   120
         Width           =   645
      End
      Begin VB.Label Label13 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Artículo"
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
         Left            =   960
         TabIndex        =   6
         Top             =   120
         Width           =   555
      End
   End
   Begin MSDBGrid.DBGrid DBGrid1 
      Height          =   5175
      Left            =   240
      OleObjectBlob   =   "Stocks.frx":5F33
      TabIndex        =   1
      ToolTipText     =   "Detalle de existencias"
      Top             =   720
      Width           =   9015
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   5520
      Top             =   120
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
      WindowShowRefreshBtn=   -1  'True
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   1440
      TabIndex        =   0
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
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha ajuste:"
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
      Left            =   360
      TabIndex        =   12
      Top             =   240
      Width           =   960
   End
End
Attribute VB_Name = "Stocks"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Art As Recordset
Dim Sto As Recordset
Dim StoA As Recordset
Dim MovA As Recordset

Dim HiSto As Recordset
Dim AjSto As Recordset
Dim Qry As QueryDef
Dim Snp As Recordset
Dim Impre As Recordset
Dim qImp As QueryDef
Dim sImp As Recordset

Dim Permiso As String
Private Sub ApagoFrame()
    Text3 = ""
    Text4 = ""
    Text1 = ""
    Text2 = ""
    Text5 = ""
    Text4.Enabled = False
    Text1.Enabled = False
    Text2.Enabled = False
    Text5.Enabled = False
    OKBut.Enabled = False
    CancelBut.Enabled = False
End Sub

Private Sub LlenoGrid()
    Screen.MousePointer = 11
    mCols = 7
    mFils = -1
    Erase Matriz
    Set Snp = Nothing
    xCons = "Consulta Stocks"
    Set Qry = DB.QueryDefs(xCons)
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils = Snp.RecordCount
        ReDim Matriz(mCols, mFils)
        For i = 0 To mFils - 1
            Matriz(0, i) = i + 1
            Matriz(1, i) = Snp("Codigo")
            Matriz(2, i) = Snp("Identificacion")
            Matriz(3, i) = Snp("Lista Articulos.Descripcion")
            Matriz(4, i) = IIf(IsNull(Snp("Stock-Ini")), 0, Snp("Stock-Ini"))
            Matriz(5, i) = IIf(IsNull(Snp("Stock-Act")), 0, Snp("Stock-Act"))
            'Matriz(6, i) = ""
            Matriz(6, i) = IIf(IsNull(Snp("Stock-Act")), 0, Snp("Stock-Act"))
            If i < mFils - 1 Then Snp.MoveNext
        Next i
    End If
    DBGrid1.Enabled = True
    DBGrid1.Refresh
    Screen.MousePointer = 0
End Sub

Private Sub PrendoFrame()
    Text4 = ""
    Text1 = ""
    Text2 = ""
    Text5 = ""
    Text4.Enabled = True
    Text1.Enabled = True
    Text2.Enabled = True
    Text5.Enabled = True
    OKBut.Enabled = True
    CancelBut.Enabled = True
End Sub

Private Sub ValidoDatos()
    If Not IsNumeric(Text1) Then
        Text1.SetFocus
        EncontroVal = 1
        Exit Sub
    End If
    If Not IsNumeric(Text2) Then
        Text2.SetFocus
        EncontroVal = 1
        Exit Sub
    End If
    If Not IsNumeric(Text5) Then
        Text5.SetFocus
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
    
    Set qImp = DB.QueryDefs("Consulta Stocks")
    Set sImp = qImp.OpenRecordset(dbOpenSnapshot)
    If sImp.RecordCount > 0 Then
        sImp.MoveFirst
        Do Until sImp.EOF
            'Agregado 19/10/05
            If sImp("Stock-Act") <> 0 Then
            
                Impre.AddNew
                Impre(0) = Date
                Impre(1) = sImp("Codigo")
                Impre(2) = sImp("Identificacion")
                Impre(3) = sImp("Lista Articulos.Descripcion")
                Impre(4) = IIf(IsNull(sImp("Stock-Ini")), 0, sImp("Stock-Ini"))
                Impre(5) = IIf(IsNull(sImp("Stock-Act")), 0, sImp("Stock-Act"))
                Impre(6) = IIf(IsNull(sImp("Costo")), 0, sImp("Costo"))
                Impre(7) = APunto(CDbl(Impre(6)) * CDbl(Impre(5)), gbSepDec)
                'Le aplico el punto después porque sino  multiplica mal
                Impre(6) = APunto(Impre(6), gbSepDec)
                Impre(8) = sImp("Tipos de Articulo.Descripcion")
                Impre.Update
                
            End If
            sImp.MoveNext
        Loop
        
        MsgBox "El stock se valorizará con los costos de la lista activa", vbInformation, "Atención"
        
        Listado "InfStock", CrystalReport1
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
    
    If Not IsDate(DateText1) Then
        BorroFechaL DateText1
        DateText1.SetFocus
        Exit Sub
    End If
    
    For i = 0 To mFils - 1
        Sto.Seek "=", Matriz(1, i)
        If Sto.NoMatch Then
            Sto.AddNew
            Sto("Articulo") = Val(Matriz(1, i))
            Sto("Stock-Ini") = CDbl(Matriz(4, i))
            'Dejo como actual el stock de estiba
            Sto("Stock-Act") = CDbl(Matriz(6, i))
            Sto.Update
            Hay = CDbl(Matriz(6, i))
        Else
            Sto.Edit
            Sto("Stock-Ini") = CDbl(Matriz(4, i))
            Sto("Stock-Act") = CDbl(Matriz(6, i))
            Sto.Update
            Hay = CDbl(Matriz(6, i))
        End If
        
        '------------------------------------
        'Actualizo stock histórico
        HiSto.Seek "=", DateText1, Matriz(1, i)
        If HiSto.NoMatch Then
            HiSto.AddNew
            HiSto("Fecha") = DateText1
            HiSto("Articulo") = Matriz(1, i)
            HiSto("Lista") = gListaC
        Else
            HiSto.Edit
        End If
        HiSto("Stock") = Hay
        HiSto.Update
        '-----------------------------------------
        'Aplico el ajuste
        aj = CDbl(Matriz(6, i)) - CDbl(Matriz(5, i))
        If aj <> 0 Then
            With AjSto
                .AddNew
                !fecha = DateText1
                !Articulo = Matriz(1, i)
                !Lista = gListaC
                !Ajuste = aj
                .Update
            End With
            '25/11/04
            StoA.Seek "=", Matriz(1, i)
            If StoA.NoMatch Then
                StoA.AddNew
                StoA("Articulo") = Matriz(1, i)
                StoA("Cantidad") = Matriz(6, i)
                StoA("Fecha") = DateText1
                StoA.Update
            Else
                StoA.Edit
                StoA("Cantidad") = CDbl(Matriz(6, i))
                If DateValue(DateText1) > DateValue(StoA("Fecha")) Then StoA("Fecha") = DateText1
                StoA.Update
            End If
            
            With MovA
                .AddNew
                !Articulo = Matriz(1, i)
                !Cantidad = aj
                !fecha = DateText1
                !Tipo_Mov = "A"
                !Sentido = IIf(aj < 0, "S", "E")
                .Update
            End With
        End If
    Next i
    Unload Me
End Sub


Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateText1) Then
            Text3.SetFocus
        Else
            BorroFechaL DateText1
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
    Set Art = DB.OpenRecordset("ARTICULOS")
        Art.Index = "Codigo"
    Set Sto = DB.OpenRecordset("STOCKS")
        Sto.Index = "Articulo"
    Set HiSto = DB.OpenRecordset("STOCK HISTORICO")
        HiSto.Index = "Fecha+Art"
        
    Set MovA = DB.OpenRecordset("Stock_Art_Mov")
    Set StoA = DB.OpenRecordset("Stock_Art")
        StoA.Index = "Articulo"
        
    Set AjSto = DB.OpenRecordset("STOCK AJUSTES")
    Set Impre = IM.OpenRecordset("IMPRESION")
    Limpio
    Permiso = qPermisos(ByVal gbNivel, "PRO04")
End Sub

Private Sub Limpio()
    mFils = -1
    mCols = 7
    Erase Matriz
    DBGrid1.Enabled = False
    DBGrid1.Refresh
    BorroFechaL DateText1
    ApagoFrame
End Sub

Private Sub OKBut_Click()
    EncontroVal = 0
    ValidoDatos
    If EncontroVal = 0 Then
        '----- Subo línea ------
        X = Val(Text3) - 1
        Matriz(4, X) = CDbl(Text1)
        Matriz(5, X) = CDbl(Text2)
        Matriz(6, X) = CDbl(Text5)
        '------------------------
        ApagoFrame
        DBGrid1.Refresh
        Text3.SetFocus
    End If
End Sub



Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text1) Then
            Text2.SetFocus
        Else
            Text1 = ""
        End If
    End If
End Sub


Private Sub Text2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text2) Then
            Text5.SetFocus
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
                    If CDbl(Matriz(4, X)) >= 0 Then Text1 = Matriz(4, X)
                    If CDbl(Matriz(5, X)) >= 0 Then Text2 = Matriz(5, X)
                    If CDbl(Matriz(6, X)) >= 0 Then Text5 = Matriz(6, X)
                    'Text1.SetFocus
                    Text5.SetFocus
                End If
            End If
        End If
    End If
End Sub


Private Sub Text5_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text5) Then
            OKBut.SetFocus
        Else
            Text5 = ""
        End If
    End If
End Sub


