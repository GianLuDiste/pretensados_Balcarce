VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form SdosBco 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Carteras - Carga de Saldo Inicial"
   ClientHeight    =   7200
   ClientLeft      =   510
   ClientTop       =   420
   ClientWidth     =   7560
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
   Icon            =   "SdosBco.frx":0000
   LinkTopic       =   "Form3"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7200
   ScaleWidth      =   7560
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command3D2 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   6000
      Picture         =   "SdosBco.frx":058A
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Cancelar las modificaciones"
      Top             =   120
      Width           =   690
   End
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   5280
      Picture         =   "SdosBco.frx":0894
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Guardar los cambios"
      Top             =   120
      Width           =   690
   End
   Begin VB.Frame Frame2 
      Height          =   900
      Left            =   240
      TabIndex        =   4
      Top             =   6000
      Width           =   6975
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
         Left            =   720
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
         Left            =   240
         MaxLength       =   100
         TabIndex        =   8
         Text            =   "Text3"
         Top             =   360
         Width           =   375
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
         Left            =   5640
         Picture         =   "SdosBco.frx":0915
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
         Left            =   6240
         Picture         =   "SdosBco.frx":2CE7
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
         Left            =   4560
         MaxLength       =   50
         TabIndex        =   1
         Text            =   "0"
         Top             =   360
         Width           =   945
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
         Left            =   360
         TabIndex        =   7
         Top             =   120
         Width           =   105
      End
      Begin VB.Label Label15 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Saldo inicial"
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
         Left            =   4560
         TabIndex        =   6
         Top             =   120
         Width           =   840
      End
      Begin VB.Label Label13 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Cartera"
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
         Left            =   840
         TabIndex        =   5
         Top             =   120
         Width           =   510
      End
   End
   Begin MSDBGrid.DBGrid DBGrid1 
      Height          =   5175
      Left            =   240
      OleObjectBlob   =   "SdosBco.frx":50B9
      TabIndex        =   0
      ToolTipText     =   "Detalle de saldos"
      Top             =   720
      Width           =   6975
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   480
      TabIndex        =   10
      ToolTipText     =   "Rango de fechas a mostrar"
      Top             =   120
      Visible         =   0   'False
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
End
Attribute VB_Name = "SdosBco"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Permiso As String
Dim ContD As Recordset
Dim Cart As Recordset
Dim Mov As Recordset
Dim ItMov As Recordset
Dim Qry As QueryDef
Dim Snp As Recordset


Private Sub ApagoFrame()
    Text3 = ""
    Text4 = ""
    Text2 = ""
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
    xCons = "Lista Carteras B"
    Set Qry = DB.QueryDefs(xCons)
    Set Snp = DB.OpenRecordset(xCons)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils = Snp.RecordCount
        ReDim Matriz(mCols, mFils)
        For i = 0 To mFils - 1
            Matriz(0, i) = i + 1
            Matriz(1, i) = Snp("Codigo")
            Matriz(2, i) = Snp("Carteras.Descripcion")
            Matriz(3, i) = Snp("Banco")
            Matriz(4, i) = Snp("Bancos.Descripcion")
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
    Text4.Enabled = True
    Text2.Enabled = True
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


Private Sub Command1_Click()
    Unload Me
End Sub

Private Sub Command3D1_Click()
        If InStr(Permiso, "M") = 0 Then
            MsgBox "No tiene autorización para Modificar", vbCritical
            Exit Sub
        End If
    
    
    For i = 0 To mFils - 1
        If CDbl(Matriz(5, i)) <> 0 Then
            ItMov.Seek "=", "SINI", Matriz(1, i)
            If Not ItMov.NoMatch Then
                'Los borro...
                Nro = ItMov("Numero")
                DB.Execute "Delete * from MOVIMIENTOS where TIPO = 'SINI' and NUMERO = " & Nro
                DB.Execute "Delete * from [MOVIMIENTOS ITEMS] where TIPO = 'SINI' and CARTERA = " & Matriz(1, i)
            End If
            '...y los vuelvo a poner
            ContD.MoveFirst
            ContD.Edit
            Cont = ContD("Ultimo")
            ContD("Ultimo") = Cont + 1
            ContD.Update
            Cont = ContD("Ultimo")
            '---------------
            Mov.AddNew
            Mov("Tipo") = "SINI"
            Mov("Numero") = Cont
            Mov("Fecha") = DateText1
            Mov("Neto") = CDbl(Matriz(5, i))
            Mov.Update
            '---------------
            ItMov.AddNew
            ItMov("Tipo") = "SINI"
            ItMov("Numero") = Cont
            ItMov("Cartera") = Matriz(1, i)
            Cart.Index = "Codigo"
            Cart.Seek "=", Matriz(1, i)
            If Not Cart.NoMatch Then
                Cl = Cart("Clase")
                Ct = Cart("Cta-Contable")
            End If
            ItMov("Clase") = Cl
            ItMov("Cta-Contable") = Ct
            ItMov("Banco") = Matriz(3, i)
            'ItMov("Nro-Int") =
            'ItMov("Comprobante") =
            ItMov("Det-Banco") = "Saldo Inicial"
            ItMov("Fecha") = DateText1
            'ItMov("Fecha-Vto") =
            ItMov("Debitos") = Matriz(5, i)
            ItMov("Creditos") = 0
            ItMov("Importe") = Matriz(5, i)
            'If Cl = "V" Or Cl = "D" Then ItMov("Saldo") = Matriz(5, i)
            ItMov.Update
            '-----------
            ItMov.AddNew
            ItMov("Tipo") = "SINI"
            ItMov("Numero") = Cont
            'ItMov("Cartera") =     De qué cartera lo descargo para que balancee?
            'ItMov("Clase") =
            'ItMov("Cta-Contable") =
            'ItMov("Banco") =
            'ItMov("Nro-Int") =
            'ItMov("Comprobante") =
            ItMov("Det-Banco") = "Saldo Inicial"
            ItMov("Fecha") = DateText1
            'ItMov("Fecha-Vto") =
            ItMov("Debitos") = 0
            ItMov("Creditos") = Matriz(5, i) * (-1)
            ItMov("Importe") = Matriz(5, i) * (-1)
            'If Cl = "V" Or Cl = "D" Then ItMov("Saldo") = Matriz(5, i)
            ItMov.Update
        End If
    Next i
    Unload Me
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
            Text3.SetFocus
        End If
End Sub

Private Sub Form_Load()
    Set Cart = DB.OpenRecordset("CARTERAS")
        Cart.Index = "Codigo"
    Set Mov = DB.OpenRecordset("MOVIMIENTOS")
        Mov.Index = "Tipo+Nro"
    Set ItMov = DB.OpenRecordset("MOVIMIENTOS ITEMS")
        ItMov.Index = "Tipo+Cart"
    Set ContD = DB.OpenRecordset("CONTADOR DEPOSITOS")
    Limpio
    Permiso = qPermisos(ByVal gbNivel, "TAB04")
End Sub

Private Sub Limpio()
    DateText1 = "01/01/1980"
    mFils = -1
    mCols = 6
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
        Matriz(5, X) = CDbl(Text2)
        '------------------------
        ApagoFrame
        DBGrid1.Refresh
        Text3.SetFocus
    End If
End Sub



Private Sub Text2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text2.Text) Then
            If CDbl(Text2.Text) > 0 Then OKBut.SetFocus
        Else
            Text2.Text = ""
        End If
    End If
End Sub


Private Sub Text3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Not IsNumeric(Text3.Text) Then
            Text3.Text = ""
        Else
            If Val(Text3.Text) <= 0 Then
                Text3.Text = ""
            Else
                X = Val(Text3.Text) - 1
                If X >= mFils Then
                    Text3 = ""
                Else
                    PrendoFrame
                    Text4.Text = Matriz(2, X)
                    Text4.Tag = Matriz(1, X)
                    If CDbl(Matriz(5, X)) > 0 Then Text2.Text = Matriz(5, X)
                    Text2.SetFocus
                End If
            End If
        End If
    End If
End Sub


