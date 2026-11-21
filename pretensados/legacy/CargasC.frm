VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form CargasC 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Carga de camiones"
   ClientHeight    =   7365
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7455
   Icon            =   "CargasC.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7365
   ScaleWidth      =   7455
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   4575
      Index           =   1
      Left            =   120
      TabIndex        =   15
      Top             =   1440
      Width           =   7215
      Begin MSDBGrid.DBGrid DBGrid2 
         Height          =   3255
         Left            =   240
         OleObjectBlob   =   "CargasC.frx":0442
         TabIndex        =   3
         Top             =   360
         Width           =   6735
      End
      Begin VB.Frame Frame5 
         Height          =   615
         Left            =   3480
         TabIndex        =   16
         Top             =   3720
         Width           =   855
         Begin VB.TextBox Text12 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   360
            TabIndex        =   7
            Text            =   "0"
            Top             =   240
            Width           =   375
         End
         Begin VB.Label Label20 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "#"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   120
            TabIndex        =   17
            Top             =   240
            Width           =   105
         End
      End
      Begin VB.CommandButton Command1 
         Appearance      =   0  'Flat
         Caption         =   "&Modificar"
         Height          =   495
         Left            =   2400
         TabIndex        =   6
         Top             =   3840
         Width           =   975
      End
      Begin VB.CommandButton Command2 
         Appearance      =   0  'Flat
         Caption         =   "&Agregar"
         Height          =   495
         Left            =   240
         TabIndex        =   4
         Top             =   3840
         Width           =   975
      End
      Begin VB.CommandButton Command3 
         Appearance      =   0  'Flat
         Caption         =   "&Eliminar"
         Height          =   495
         Left            =   1320
         TabIndex        =   5
         Top             =   3840
         Width           =   975
      End
   End
   Begin VB.Frame Frame2 
      Height          =   1215
      Index           =   0
      Left            =   120
      TabIndex        =   19
      Top             =   6000
      Width           =   5655
      Begin VB.ComboBox Combo3 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1200
         Sorted          =   -1  'True
         TabIndex        =   8
         Text            =   "Combo3"
         Top             =   360
         Width           =   4095
      End
      Begin MSMask.MaskEdBox DateText1 
         Height          =   300
         Left            =   1200
         TabIndex        =   9
         ToolTipText     =   "Fecha de la OC"
         Top             =   720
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
         Caption         =   "Fecha"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   360
         TabIndex        =   22
         Top             =   720
         Width           =   450
      End
      Begin VB.Label Label13 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Empleado"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   360
         TabIndex        =   20
         Top             =   360
         Width           =   705
      End
   End
   Begin VB.CommandButton Command3D2 
      Appearance      =   0  'Flat
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   495
      Left            =   6000
      TabIndex        =   11
      ToolTipText     =   "Cancela las modificaciones"
      Top             =   6720
      Width           =   1290
   End
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Caption         =   "&Grabar"
      Height          =   495
      Left            =   6000
      TabIndex        =   10
      ToolTipText     =   "Guarda los cambios efectuados"
      Top             =   6120
      Width           =   1290
   End
   Begin VB.Frame Frame1 
      Height          =   1455
      Index           =   0
      Left            =   120
      TabIndex        =   12
      Top             =   0
      Width           =   7215
      Begin VB.TextBox Text3 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   5520
         MaxLength       =   50
         TabIndex        =   23
         Text            =   "0"
         Top             =   720
         Width           =   1095
      End
      Begin VB.TextBox Text2 
         Height          =   285
         Left            =   1080
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   2
         Text            =   "Text2"
         Top             =   360
         Width           =   5535
      End
      Begin VB.TextBox Text1 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   3240
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   1
         Text            =   "0"
         ToolTipText     =   "Nro. de la OC"
         Top             =   720
         Width           =   1215
      End
      Begin VB.TextBox IntText1 
         Alignment       =   2  'Center
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   0
         Text            =   "0"
         ToolTipText     =   "Número Interno"
         Top             =   720
         Width           =   1095
      End
      Begin VB.Label Label3 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Importe"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   4800
         TabIndex        =   24
         Top             =   720
         Width           =   525
      End
      Begin VB.Label Label10 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   480
         TabIndex        =   18
         Top             =   360
         Width           =   480
      End
      Begin VB.Label Label21 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nº Remito"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   2280
         TabIndex        =   14
         Top             =   720
         Width           =   720
      End
      Begin VB.Label Label28 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nº Int."
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   480
         TabIndex        =   13
         Top             =   720
         Width           =   450
      End
   End
   Begin VB.Label Label17 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "xxxxxxxxxx"
      ForeColor       =   &H000000C0&
      Height          =   315
      Left            =   240
      TabIndex        =   21
      Top             =   5280
      Width           =   720
   End
End
Attribute VB_Name = "CargasC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim op As String
Dim Fila As Long
Dim RemIt As Recordset
Dim Carg As Recordset
Dim Empl As Recordset

Private Sub AgregoItem()
    ApagoCampos
    PrendoBotones
    If mFils2 < 0 Then mFils2 = 0
    mFils2 = mFils2 + 1
    ReDim Preserve Matriz2(mCols2, mFils2)
    '--------------------
    Matriz2(0, mFils2 - 1) = mFils2
    Matriz2(1, mFils2 - 1) = Combo3.Text
    Matriz2(2, mFils2 - 1) = Combo3.Tag
    Matriz2(3, mFils2 - 1) = DateText1
    '--------------------
    Divido
    DBGrid2.Refresh
    DBGrid2.Enabled = True
End Sub


Private Sub Divido()
    If mFils2 > 0 Then
        Importe = CDbl(Text3)
        Filas = mFils2
        CadaUno = CDbl(Importe) / Filas
        For i = 0 To mFils2 - 1
            Matriz2(4, i) = CadaUno
        Next i
        DBGrid2.Refresh
    End If
End Sub

Private Sub EditoItem()
    ApagoCampos
    PrendoBotones
    Fila = Val(Text12) - 1
    '--------------------
    Matriz2(1, Fila) = Combo3.Text
    Matriz2(2, Fila) = Combo3.Tag
    Matriz2(3, Fila) = DateText1
    '--------------------
    Divido
    DBGrid2.Refresh
    DBGrid2.Enabled = True
    Frame5.Visible = False
End Sub

Private Sub Grabo()
    'On Error GoTo ErrorHandler
    DBEngine.BeginTrans
    DB.Execute "Delete * from [CARGAS] where [REMITO]= " & IntText1
  
    'Cabecera Remit
    RemIt.Index = "Nro-Int"    '<<<
    RemIt.Seek "=", Trim(IntText1)     '<<<
    RemIt.Edit '<<<
    RemIt("Imp-Carga") = CDbl(Text3)
    RemIt.Update  '<<<
    '---------------------------------------------
    'Ítems
    For i = 0 To mFils2 - 1
        Carg.AddNew
        Carg("Remito") = IntText1
        Carg("Empleado") = Matriz2(2, i)
        Carg("Importe") = CDbl(Matriz2(4, i))
        If IsDate(Matriz2(3, i)) Then Carg("Fecha") = Matriz2(3, i)
        Carg.Update
    Next i
    
    DBEngine.CommitTrans
    Command3D2_Click
    Exit Sub

ErrorHandler:
    MsgBox "Operación Anulada", 16
    DBEngine.Rollback
    Command3D2_Click
    Exit Sub
End Sub

Private Sub Limpio()
    op = ""
    IntText1.Text = 0
    Text1.Text = ""
    Text2.Text = ""
    Text3 = 0
    Text12.Text = ""
    BorroFechaL DateText1
    Combo3.Clear: Combo3.Tag = "": Combo3.Text = ""
    Label17.Caption = ""
    ApagoCampos
    Command2.Enabled = False
    Command3.Enabled = False
    Command1.Enabled = False
    mFils2 = -1
    mCols2 = 5
    Erase Matriz2
    DBGrid2.Enabled = False
    DBGrid2.Refresh
    Frame5.Visible = False
End Sub



Private Sub ValidoDatos()
End Sub
Private Sub ValidoItem()
    Valido Me, Empl, "Descripcion", Combo3.Text, "Codigo", Combo3
    If EncontroVal = 1 Then
        Combo3.Text = ""
        Combo3.Tag = ""
        Combo3.SetFocus
        Exit Sub
    End If
    If Not IsDate(DateText1) Then
        EncontroVal = 1
        BorroFechaL DateText1
        DateText1.SetFocus
        Exit Sub
    End If
End Sub











Private Sub Combo3_GotFocus()
    Foco Combo3
End Sub


Private Sub Combo3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Fil = "Baja <> 'S'"
        BCombo Me, Combo3, "Empleados", "DESCRIPCION", "CODIGO", 2, Format$(Fil), Empl
        If Combo3.Tag <> "" Then DateText1.SetFocus
    End If
End Sub


Private Sub Command1_Click()
    op = "M"
    Text12 = ""
    Frame5.Visible = True
    Text12.SetFocus
End Sub

Private Sub Command2_Click()
    PrendoCampos
    ApagoBotones
    Label17.Caption = "Agregando ..."
    op = "A"
    Combo3.SetFocus
End Sub

Private Sub Command3_Click()
    op = "B"
    Text12 = ""
    Frame5.Visible = True
    Text12.SetFocus
End Sub


Private Sub Command3D1_Click()
    EncontroVal = 0
  '  ValidoDatos
    If EncontroVal = 0 Then Grabo
End Sub


Private Sub Command3D2_Click()
    Limpio
    Unload Me
End Sub


Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText1 <> "" Then
            If IsDate(DateText1) Then
                EncontroVal = 0
                ValidoItem
                If EncontroVal = 0 Then
                    If op = "A" Then
                        AgregoItem
                    Else
                        EditoItem
                    End If
                Else
                    ApagoCampos
                    PrendoBotones
                End If
                Combo3.Clear: Combo3.Text = "": Combo3.Tag = ""
                BorroFechaL DateText1
                If Command2.Enabled = True Then Command2.SetFocus
            Else
                BorroFechaL DateText1
            End If
        End If
    End If
End Sub




Private Sub DBGrid2_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    LeoDatosM ByVal RowBuf, StartLocation, ByVal ReadPriorRows, Matriz2, mFils2
End Sub


Private Sub Form_Activate()
    IntText1_KeyPress (13)
    Text3.SetFocus
End Sub

Private Sub Form_Load()
    Set RemIt = DB.OpenRecordset("Remitos")
    Set Carg = DB.OpenRecordset("Cargas")
    Set Empl = DB.OpenRecordset("Empleados")
    Limpio
End Sub
Private Sub Renumero()
    For i = 0 To mFils2 - 1
        Matriz2(0, i) = i + 1
    Next i
End Sub


Private Sub ApagoBotones()
    Command2.Enabled = False
    Command3.Enabled = False
    Command1.Enabled = False
End Sub


Private Sub PrendoCampos()
    Combo3.Enabled = True
    DateText1.Enabled = True
End Sub


Private Sub ApagoCampos()
    Combo3.Enabled = False
    DateText1.Enabled = False
End Sub


Sub LlenoGrid()
    Screen.MousePointer = 11
    mCols2 = 5
    mFils2 = -1
    Erase Matriz2
    Set Snp = Nothing
    xCons = "Cargas Remito"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Nro = IntText1
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils2 = Snp.RecordCount
        ReDim Matriz2(mCols2, mFils2)
        For i = 0 To mFils2 - 1
            Matriz2(0, i) = i + 1
            Matriz2(1, i) = Snp("Descripcion")
            Matriz2(2, i) = Snp("Empleado")
            Matriz2(3, i) = Snp("Fecha")
            Matriz2(4, i) = Format(Snp("Importe"), "Fixed")
            If i < mFils2 - 1 Then Snp.MoveNext
        Next i
    End If
    DBGrid2.Enabled = True
    DBGrid2.Refresh
    Screen.MousePointer = 0
End Sub

Private Sub IntText1_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub IntText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(IntText1) Then
            RemIt.Index = "Nro-Int"
            RemIt.Seek "=", IntText1
            If Not RemIt.NoMatch Then
                LlenoGrid
                Command2.Enabled = True
                Command3.Enabled = True
                Command1.Enabled = True
                Text3.SetFocus
            End If
        Else
            IntText1 = 0
        End If
    End If
End Sub


Private Sub PrendoBotones()
    Command2.Enabled = True
    Command3.Enabled = True     'antes no
    Command1.Enabled = True
End Sub


Private Sub Text12_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Not IsNumeric(Text12) Then
            Text12 = ""
            Frame5.Visible = False
            Exit Sub
        End If
        X = Val(Text12)       'X = #
        fff = -1
        For k = 0 To mFils2 - 1
            If Val(Matriz2(0, k)) = X Then
                fff = k
                Exit For
            End If
        Next k
        If fff >= 0 Then
            If op = "B" Then
                r = MsgBox("¿Confirma la eliminación del ítem " & Matriz2(0, fff) & "?", 36)
                If r = 6 Then
                    BorroFilaM DBGrid2, ByVal fff, Matriz2, mFils2, mCols2
                    Renumero
                End If
                Text12 = ""
                op = ""
                ApagoCampos
                PrendoBotones
                Frame5.Visible = False
                DBGrid2.Refresh
                If Command2.Enabled = True Then Command2.SetFocus
            Else
                Combo3.Text = Matriz2(1, fff)
                Combo3.Tag = Matriz2(2, fff)
                DateText1 = Matriz2(3, fff)
                PrendoCampos
                ApagoBotones
                Combo3.SetFocus
            End If
        End If
    End If
End Sub



Private Sub Text3_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text3) Then
            Text3 = Format(Text3, "Fixed")
            Divido
            If Command2.Enabled = True Then Command2.SetFocus
        Else
            Text3 = 0
        End If
    End If
End Sub


