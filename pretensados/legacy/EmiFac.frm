VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form EmiFac 
   Appearance      =   0  'Flat
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Impresión de Facturas"
   ClientHeight    =   5205
   ClientLeft      =   90
   ClientTop       =   525
   ClientWidth     =   8775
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
   HelpContextID   =   8300
   Icon            =   "EmiFac.frx":0000
   LinkTopic       =   "Form3"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5205
   ScaleWidth      =   8775
   StartUpPosition =   2  'CenterScreen
   Begin MSDBGrid.DBGrid DBGrid1 
      Height          =   3615
      Left            =   120
      OleObjectBlob   =   "EmiFac.frx":058A
      TabIndex        =   21
      Top             =   1440
      Width           =   5415
   End
   Begin VB.CommandButton Command3D2 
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
      Height          =   975
      Left            =   5640
      Picture         =   "EmiFac.frx":1290
      Style           =   1  'Graphical
      TabIndex        =   20
      Top             =   2760
      Width           =   1455
   End
   Begin VB.CommandButton Command3D4 
      Appearance      =   0  'Flat
      Caption         =   "&Salir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   7200
      MaskColor       =   &H00E0E0E0&
      Picture         =   "EmiFac.frx":1C92
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   2760
      Width           =   1455
   End
   Begin VB.Frame Panel3D5 
      Height          =   1335
      Left            =   5640
      TabIndex        =   7
      Top             =   1320
      Width           =   3015
      Begin VB.TextBox IntText1 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   0  'None
         ForeColor       =   &H00808000&
         Height          =   255
         Left            =   1800
         TabIndex        =   5
         Text            =   "0"
         Top             =   720
         Width           =   855
      End
      Begin VB.TextBox IntText6 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   0  'None
         ForeColor       =   &H00808000&
         Height          =   255
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   4
         Text            =   "0"
         Top             =   360
         Width           =   855
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Hacer pausa cada"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   240
         TabIndex        =   13
         Top             =   720
         Width           =   1320
      End
      Begin VB.Label Label9 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Total a Imprimir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   240
         TabIndex        =   14
         Top             =   360
         Width           =   1065
      End
   End
   Begin VB.Frame Panel3D4 
      Caption         =   " Imprimiendo Nº  "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   5640
      TabIndex        =   10
      Top             =   3840
      Width           =   3015
      Begin VB.TextBox IntText8 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   255
         Left            =   1800
         TabIndex        =   19
         Text            =   "0"
         Top             =   240
         Width           =   975
      End
      Begin VB.TextBox IntText4 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   0  'None
         ForeColor       =   &H00800080&
         Height          =   255
         Left            =   1800
         TabIndex        =   12
         Text            =   "0"
         Top             =   600
         Width           =   975
      End
      Begin VB.TextBox IntText3 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   0  'None
         ForeColor       =   &H00800080&
         Height          =   255
         Left            =   360
         TabIndex        =   11
         Text            =   "0"
         Top             =   600
         Width           =   975
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "de"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1440
         TabIndex        =   8
         Top             =   600
         Width           =   225
      End
   End
   Begin VB.Frame Panel3D3 
      Caption         =   "  Rango de Impresión ...  "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   120
      TabIndex        =   9
      Top             =   120
      Width           =   8535
      Begin VB.ComboBox Combo2 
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
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   2640
         Sorted          =   -1  'True
         TabIndex        =   1
         Text            =   "Combo2"
         Top             =   480
         Width           =   975
      End
      Begin VB.TextBox IntText9 
         Alignment       =   2  'Center
         ForeColor       =   &H00000080&
         Height          =   255
         Left            =   6960
         TabIndex        =   3
         Text            =   "0"
         Top             =   480
         Width           =   1095
      End
      Begin VB.ComboBox Combo1 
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
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   840
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   480
         Width           =   735
      End
      Begin VB.TextBox IntText2 
         Alignment       =   2  'Center
         ForeColor       =   &H00000080&
         Height          =   255
         Left            =   4560
         TabIndex        =   2
         Text            =   "0"
         Top             =   480
         Width           =   1095
      End
      Begin VB.Label Label7 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Hasta Nº"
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
         Left            =   6120
         TabIndex        =   18
         Top             =   480
         Width           =   645
      End
      Begin VB.Label Label6 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Desde Nº"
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
         Left            =   3720
         TabIndex        =   17
         Top             =   480
         Width           =   690
      End
      Begin VB.Label Label5 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Sucursal"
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
         Left            =   1800
         TabIndex        =   16
         Top             =   480
         Width           =   615
      End
      Begin VB.Label Label3 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Tipo"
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
         TabIndex        =   15
         Top             =   480
         Width           =   315
      End
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   0
      Top             =   0
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
   End
End
Attribute VB_Name = "EmiFac"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Sucur As Recordset
Dim Factu As Recordset
Dim RenFac As Recordset
Dim qFac As QueryDef
Dim sFac As Recordset

Dim van As Integer
Dim cual As Long

Private Sub Combo1_GotFocus()
    Foco Combo1
End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Combo1.Text = "" Then
            Combo1.SetFocus
        Else
            Combo2.SetFocus
        End If
    End If
End Sub

Private Sub Combo2_GotFocus()
    Foco Combo2
End Sub


Private Sub Combo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo2, "Sucursales", "DESCRIPCION", "CODIGO", 2, "", Sucur
        If Combo2.Tag <> "" Then UltFac
    End If
End Sub


Private Sub Command3D2_Click()
    van = 0
    If sFac.RecordCount > 0 Then
        sFac.MoveLast: sFac.MoveFirst
        For i = 1 To Val(IntText6)
            van = van + 1
            IntText3 = i
            IntText8 = sFac("Nro-Fac")
            cual = sFac("Nro-Fac")
            ImprimoFactura
            If van = Val(IntText1) Then
                Response = MsgBox("¿ Continúa la Impresión ?", 36, "VERIFIQUE LA IMPRESORA")
                van = 0
                If Response <> 6 Then GoTo Mal:
            End If
            If i <> sFac.RecordCount Then sFac.MoveNext
        Next i
        GoTo OK
    Else
        MsgBox "No existen comprobantes a imprimir dentro del rango especificado", 48
        Exit Sub
    End If

Mal:
    MsgBox "Impresión Interrumpida", 16
    IntText1.Text = 0
    IntText3.Text = 0
    Exit Sub
    
OK:
    MsgBox "Impresión Terminada OK", 64

End Sub

Private Sub Command3D4_Click()
    Unload Me
End Sub

Private Sub DBGrid1_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    LeoDatos ByVal RowBuf, StartLocation, ByVal ReadPriorRows
End Sub


Private Sub Form_Activate()
    Combo1.SetFocus
End Sub

Private Sub Form_Load()
     Set Sucur = DB.OpenRecordset("Sucursales")
     Set Factu = DB.OpenRecordset("Facturas")
     Set RenFac = DB.OpenRecordset("Facturas Items")

     Combo1.AddItem "A": Combo1.AddItem "B": Combo1.AddItem "X"
     Lleno Sucur, Combo2, "Descripcion"
End Sub

Private Sub ImprimoFactura()
    z = "{FACTURAS.NRO-FAC} = " & cual
    CrystalReport1.SelectionFormula = z
    ListadoI "Factura", CrystalReport1
End Sub

Private Sub IntText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Val(IntText1) > Val(IntText6) Then IntText1 = IntText6
        Command3D2.SetFocus
    End If
End Sub

Private Sub IntText2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        IntText2 = Format(IntText2, "00000000")
        IntText9.SetFocus
    End If
End Sub

Private Sub IntText9_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        IntText9 = Format(IntText9, "00000000")
        If Val(IntText9) < Val(IntText2) Then
            IntText9.SetFocus
        Else
            TraigoFac
            IntText1.SetFocus
        End If
    End If
End Sub

Private Sub TraigoFac()
    mFils = -1
    mCols = 4
    Erase Matriz
    Set sFac = Nothing
    Set qFac = DB.QueryDefs("Comprobantes x Nro")
    qFac!Let = Trim(Combo1.Text)
    qFac!Suc = Trim(Combo2.Text)
    qFac!N1 = IntText2.Text
    qFac!N2 = IntText9.Text
    Set sFac = qFac.OpenRecordset(dbOpenSnapshot)
    If sFac.RecordCount > 0 Then
        sFac.MoveLast: sFac.MoveFirst
        IntText4.Text = sFac.RecordCount
        IntText6.Text = sFac.RecordCount
        mFils = sFac.RecordCount
        ReDim Matriz(mCols, mFils)
        For i = 0 To mFils - 1
            Matriz(0, i) = sFac("Nro-Fac")
            Matriz(1, i) = sFac("Razon-Social")
            Matriz(2, i) = sFac("Importe-Neto")
            Matriz(3, i) = sFac("Nro-Int")
            If i < mFils - 1 Then sFac.MoveNext
        Next i
        Command3D2.Enabled = True
        DBGrid1.Refresh
    Else
        MsgBox "No existen Comprobantes a imprimir dentro del rango especificado", 48
        Command3D2.Enabled = False
    End If
End Sub

Private Sub UltFac()
    Sucur.Index = "Codigo"
    Sucur.Seek "=", Combo2.Tag
    If Sucur.NoMatch Then
        MsgBox "Sucursal inexistente", 16
        Combo2.SetFocus
    Else
        Select Case Combo1.Text
            Case "A"
                IntText9 = Sucur("FacA")
            Case "B"
                IntText9 = Sucur("FacB")
            Case "X"
                IntText9 = Sucur("FacX")
            Case Else
                Combo1.SetFocus
                Exit Sub
        End Select
        IntText2.SetFocus
    End If
End Sub

