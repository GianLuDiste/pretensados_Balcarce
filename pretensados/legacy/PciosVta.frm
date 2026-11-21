VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form PciosVta 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Informe de precios de venta"
   ClientHeight    =   7350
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
   Icon            =   "PciosVta.frx":0000
   LinkTopic       =   "Form3"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7350
   ScaleWidth      =   9570
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox Combo1 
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
      Left            =   1920
      Sorted          =   -1  'True
      TabIndex        =   0
      Text            =   "Combo1"
      Top             =   120
      Width           =   3615
   End
   Begin VB.TextBox Text5 
      Alignment       =   1  'Right Justify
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
      Left            =   1920
      MaxLength       =   50
      TabIndex        =   1
      Text            =   "0"
      Top             =   480
      Width           =   585
   End
   Begin VB.Frame Frame2 
      Height          =   900
      Left            =   240
      TabIndex        =   9
      Top             =   6240
      Width           =   9015
      Begin VB.TextBox Text6 
         Alignment       =   1  'Right Justify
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
         Left            =   5640
         MaxLength       =   50
         TabIndex        =   18
         Text            =   "0"
         Top             =   360
         Width           =   675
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
         TabIndex        =   15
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
         Left            =   240
         MaxLength       =   100
         TabIndex        =   14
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
         Left            =   7560
         Picture         =   "PciosVta.frx":058A
         Style           =   1  'Graphical
         TabIndex        =   7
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
         Left            =   8160
         Picture         =   "PciosVta.frx":0B14
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "Descarta el nuevo artículo"
         Top             =   240
         Width           =   570
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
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
         Left            =   4680
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   5
         Text            =   "0"
         Top             =   360
         Width           =   915
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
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
         Left            =   6360
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   6
         Text            =   "0"
         Top             =   360
         Width           =   1065
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "%"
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
         Left            =   5880
         TabIndex        =   19
         Top             =   120
         Width           =   120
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
         TabIndex        =   13
         Top             =   120
         Width           =   105
      End
      Begin VB.Label Label16 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Pcio.Venta"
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
         Left            =   6480
         TabIndex        =   12
         Top             =   120
         Width           =   780
      End
      Begin VB.Label Label15 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Costo"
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
         TabIndex        =   11
         Top             =   120
         Width           =   405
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
         TabIndex        =   10
         Top             =   120
         Width           =   555
      End
   End
   Begin VB.CommandButton Command1 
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
      Left            =   7920
      Picture         =   "PciosVta.frx":109E
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Cancelar"
      Top             =   240
      Width           =   1176
   End
   Begin VB.CommandButton Command3D1 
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
      Picture         =   "PciosVta.frx":1AA0
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Imprimir"
      Top             =   240
      Width           =   1176
   End
   Begin MSDBGrid.DBGrid DBGrid1 
      Height          =   5175
      Left            =   240
      OleObjectBlob   =   "PciosVta.frx":24A2
      TabIndex        =   4
      ToolTipText     =   "Detalle de precios"
      Top             =   960
      Width           =   9015
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   6120
      Top             =   120
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
      WindowShowRefreshBtn=   -1  'True
   End
   Begin VB.Label Label5 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Lista base"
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
      TabIndex        =   20
      Top             =   120
      Width           =   720
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "%"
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
      Left            =   2640
      TabIndex        =   17
      Top             =   510
      Width           =   120
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Aplicar sobre costo:"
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
      TabIndex        =   16
      Top             =   510
      Width           =   1395
   End
End
Attribute VB_Name = "PciosVta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Art As Recordset
Dim Lista As Recordset
Dim LisIt As Recordset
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
    Text6 = ""
    Text2 = ""
    Text4.Enabled = False
    Text1.Enabled = False
    Text6.Enabled = False
    Text2.Enabled = False
    OKBut.Enabled = False
    CancelBut.Enabled = False
End Sub

Private Sub LlenoGrid()
    LisIt.Index = "Lista+Art"
    
    Screen.MousePointer = 11
    mCols = 7
    mFils = -1
    Erase Matriz
    Set Snp = Nothing
    xCons = "Lista Articulos"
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
            Matriz(3, i) = Snp("Descripcion")
            'Matriz(4, i) = IIf(IsNull(Snp("Costo")), 0, Snp("Costo"))
            Matriz(5, i) = Text5
            'Matriz(6, i) = IIf(IsNull(Snp("Costo")), 0, Snp("Costo") + (Snp("Costo") * cdbl(Text5) / 100))
            
            'Modificado 27/12/03, xq no coincidía el precio de costo con el del sist. de cómputos
            LisIt.Seek "=", Combo1.Tag, Snp("Codigo")
            If LisIt.NoMatch Then
                Costo = 0
            Else
                Costo = LisIt("Costo")
            End If
            Matriz(4, i) = Costo
            Matriz(6, i) = Costo + Costo * CDbl(Text5) / 100
            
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
    Text6 = ""
    Text4.Enabled = True
    Text1.Enabled = True
    Text6.Enabled = True
    Text2.Enabled = True
    OKBut.Enabled = True
    CancelBut.Enabled = True
End Sub

Private Sub ValidoDatos()
    If Not IsNumeric(Text6) Then
        Text2.SetFocus
        EncontroVal = 1
        Exit Sub
    End If
End Sub

Private Sub CancelBut_Click()
    ApagoFrame
    Command1.SetFocus
End Sub


Private Sub Combo1_GotFocus()
    Foco Combo1
End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo1, "Costos", "Descripcion", "Codigo", 2, "", Lista
        If Combo1.Tag <> "" Then Text5.SetFocus
    End If
End Sub


Private Sub Command1_Click()
    Unload Me
End Sub

Private Sub Command3D1_Click()
        If InStr(Permiso, "I") = 0 Then
            MsgBox "No tiene autorización para Imprimir", vbCritical
            Exit Sub
        End If
    IM.Execute "Delete * from IMPRESION"
    For i = 0 To mFils - 1
        Impre.AddNew
        Impre(0) = Matriz(1, i)
        Impre(1) = Matriz(2, i)
        Impre(2) = Matriz(3, i)
        Impre(3) = APunto(CDbl(Matriz(4, i)), gbSepDec)
        Impre(4) = APunto(CDbl(Matriz(6, i)), gbSepDec)
        Impre.Update
    Next i
    Listado "PciosVta", CrystalReport1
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
        Combo1.SetFocus
    End If
End Sub

Private Sub Form_Load()
    Set Art = DB.OpenRecordset("ARTICULOS")
        Art.Index = "Codigo"
    Set Impre = IM.OpenRecordset("IMPRESION")
    
    Set Lista = DB.OpenRecordset("Costos")
    Set LisIt = DB.OpenRecordset("Costos Items")
    Lleno Lista, Combo1, "Descripcion"
    
    Limpio
    Permiso = qPermisos(ByVal gbNivel, "PRO11")
End Sub

Private Sub Limpio()
    Text5 = ""
    mFils = -1
    mCols = 7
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
        Matriz(4, X) = CDbl(Text1)
        Matriz(5, X) = CDbl(Text6)
        Matriz(6, X) = CDbl(Text2)
        '------------------------
        ApagoFrame
        DBGrid1.Refresh
        Text3.SetFocus
    End If
End Sub



Private Sub Text3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Not IsNumeric(Text3.Text) Then
            Text3 = ""
        Else
            If Val(Text3.Text) <= 0 Then
                Text3 = ""
            Else
                X = Val(Text3.Text) - 1
                If X >= mFils Then
                    Text3.Text = ""
                Else
                    PrendoFrame
                    Text4.Text = Matriz(2, X)
                    Text4.Tag = Matriz(1, X)
                    If CDbl(Matriz(4, X)) > 0 Then Text1 = Matriz(4, X)
                    If CDbl(Matriz(5, X)) > 0 Then Text6 = Matriz(5, X)
                    If CDbl(Matriz(6, X)) > 0 Then Text2 = Matriz(6, X)
                    Text6.SetFocus
                End If
            End If
        End If
    End If
End Sub


Private Sub Text5_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text5.Text) Then
            Text5.Text = ADecimal(gbSepDec, Text5.Text)
            LlenoGrid
            Command3D1.SetFocus
        Else
            Text5.Text = ""
        End If
    End If
End Sub


Private Sub Text6_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text6) Then
            Text2.Text = ADecimal(gbSepDec, CDbl(Text1.Text) + CDbl(Text1.Text) * CDbl(Text6.Text) / 100)
            OKBut.SetFocus
        Else
            Text6 = ""
        End If
    End If
End Sub


