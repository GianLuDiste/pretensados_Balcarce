VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form Hijos 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Empleados (Hijos)"
   ClientHeight    =   7365
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7680
   Icon            =   "Hijos.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7365
   ScaleWidth      =   7680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command3D2 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   6360
      Picture         =   "Hijos.frx":058A
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Cancelar las modificaciones"
      Top             =   6720
      Width           =   930
   End
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   6360
      Picture         =   "Hijos.frx":0894
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Guardar los cambios"
      Top             =   6120
      Width           =   930
   End
   Begin VB.Frame Frame2 
      Height          =   1215
      Index           =   0
      Left            =   120
      TabIndex        =   16
      Top             =   6000
      Width           =   5895
      Begin VB.TextBox Text2 
         Height          =   285
         Left            =   1080
         MaxLength       =   50
         TabIndex        =   6
         Text            =   "Text2"
         Top             =   360
         Width           =   4515
      End
      Begin VB.TextBox Text10 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1200
         MaxLength       =   50
         TabIndex        =   17
         Text            =   "0"
         Top             =   240
         Visible         =   0   'False
         Width           =   825
      End
      Begin MSMask.MaskEdBox DateText1 
         Height          =   300
         Left            =   1080
         TabIndex        =   7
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
         Caption         =   "Fec. Nac."
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   240
         TabIndex        =   20
         Top             =   720
         Width           =   705
      End
      Begin VB.Label Label13 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nombre"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   240
         TabIndex        =   18
         Top             =   360
         Width           =   555
      End
   End
   Begin VB.Frame Frame1 
      Height          =   975
      Index           =   0
      Left            =   120
      TabIndex        =   11
      Top             =   0
      Width           =   7455
      Begin VB.TextBox Text1 
         Height          =   285
         Left            =   1080
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   0
         Text            =   "Text1"
         Top             =   360
         Width           =   6135
      End
      Begin VB.TextBox IntText1 
         Alignment       =   2  'Center
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   5040
         Locked          =   -1  'True
         TabIndex        =   10
         Text            =   "0"
         ToolTipText     =   "Número Interno"
         Top             =   360
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.Label Label10 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Empleado"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   240
         TabIndex        =   15
         Top             =   360
         Width           =   705
      End
   End
   Begin VB.Frame Frame1 
      Height          =   4815
      Index           =   1
      Left            =   120
      TabIndex        =   12
      Top             =   960
      Width           =   7455
      Begin MSDBGrid.DBGrid DBGrid2 
         Height          =   3735
         Left            =   240
         OleObjectBlob   =   "Hijos.frx":0915
         TabIndex        =   1
         Top             =   360
         Width           =   6975
      End
      Begin VB.Frame Frame5 
         Height          =   615
         Left            =   3480
         TabIndex        =   13
         Top             =   4080
         Width           =   855
         Begin VB.TextBox Text12 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   360
            TabIndex        =   5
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
            TabIndex        =   14
            Top             =   240
            Width           =   105
         End
      End
      Begin VB.CommandButton Command1 
         Appearance      =   0  'Flat
         Caption         =   "&Modificar"
         Height          =   495
         Left            =   2400
         Picture         =   "Hijos.frx":1477
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "Modificar"
         Top             =   4200
         Width           =   975
      End
      Begin VB.CommandButton Command2 
         Appearance      =   0  'Flat
         Caption         =   "&Agregar"
         Height          =   495
         Left            =   240
         Picture         =   "Hijos.frx":1A01
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Agregar"
         Top             =   4200
         Width           =   975
      End
      Begin VB.CommandButton Command3 
         Appearance      =   0  'Flat
         Caption         =   "&Eliminar"
         Height          =   495
         Left            =   1320
         Picture         =   "Hijos.frx":1D8B
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Eliminar"
         Top             =   4200
         Width           =   975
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
      TabIndex        =   19
      Top             =   5760
      Width           =   720
   End
End
Attribute VB_Name = "Hijos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim op As String
Dim Fila As Long
Dim Emp As Recordset
Dim Hij As Recordset

Private Sub AgregoItem()
    ApagoCampos
    PrendoBotones
    If mFils2 < 0 Then mFils2 = 0
    mFils2 = mFils2 + 1
    ReDim Preserve Matriz2(mCols2, mFils2)
    '--------------------
    Matriz2(0, mFils2 - 1) = mFils2
    Matriz2(1, mFils2 - 1) = Text2
    Matriz2(2, mFils2 - 1) = DateText1
    '--------------------
    DBGrid2.Refresh
    DBGrid2.Enabled = True
End Sub


Private Sub EditoItem()
    ApagoCampos
    PrendoBotones
    Fila = Val(Text12) - 1
    '--------------------
    Matriz2(1, Fila) = Text2
    Matriz2(2, Fila) = DateText1
    '--------------------
    DBGrid2.Refresh
    DBGrid2.Enabled = True
    Frame5.Visible = False
End Sub

Private Sub Grabo()
    'On Error GoTo ErrorHandler
    DBEngine.BeginTrans
    DB.Execute "Delete * from [HIJOS] where [EMPLEADO]= " & IntText1
  
    'Cabecera
    Emp.Index = "Codigo"    '<<<
    Emp.Seek "=", Trim(IntText1)     '<<<
    Emp.Edit '<<<
    Emp("Hijos") = mFils2
    Emp.Update  '<<<
    '---------------------------------------------
    'Ítems
    For i = 0 To mFils2 - 1
        Hij.AddNew
        Hij("Empleado") = IntText1
        Hij("HNombre") = Matriz2(1, i)
        If IsDate(Matriz2(2, i)) Then Hij("HFec-Nac") = Matriz2(2, i)
        Hij.Update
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
    Text2.Text = ""
    Text12.Text = ""
    BorroFechaL DateText1
    Label17.Caption = ""
    ApagoCampos
    Command2.Enabled = False
    Command3.Enabled = False
    Command1.Enabled = False
    mFils2 = -1
    mCols2 = 3
    Erase Matriz2
    DBGrid2.Enabled = False
    DBGrid2.Refresh
    Frame5.Visible = False
End Sub



Private Sub ValidoItem()
    For i = 0 To mFils2 - 1
        If Matriz2(1, i) = Text2 And Val(Matriz2(0, i)) <> Val(Text12) Then
            EncontroVal = 1
            MsgBox "Nombre repetido", vbCritical
            Command2.Enabled = True
            Exit Sub
        End If
    Next i
    If Text2 = "" Then
        EncontroVal = 1
        Text2.SetFocus
        Exit Sub
    End If
    If Not IsDate(DateText1) Then
        EncontroVal = 1
        BorroFechaL DateText1
        DateText1.SetFocus
        Exit Sub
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
    Text2.SetFocus
End Sub

Private Sub Command3_Click()
    op = "B"
    Text12 = ""
    Frame5.Visible = True
    Text12.SetFocus
End Sub


Private Sub Command3D1_Click()
    EncontroVal = 0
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
                Text2 = ""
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
    If Command2.Enabled = True Then Command2.SetFocus
End Sub

Private Sub Form_Load()
    Set Emp = DB.OpenRecordset("Empleados")
    Set Hij = DB.OpenRecordset("Hijos")
    Limpio
End Sub
Private Sub Renumero()
    For i = 0 To mFils2 - 1
        Matriz2(0, i) = i
    Next i
End Sub


Private Sub ApagoBotones()
    Command2.Enabled = False
    Command3.Enabled = False
    Command1.Enabled = False
End Sub


Private Sub PrendoCampos()
    Text2.Enabled = True
    DateText1.Enabled = True
End Sub


Private Sub ApagoCampos()
    Text2.Enabled = False
    DateText1.Enabled = False
End Sub


Sub LlenoGrid()
    Screen.MousePointer = 11
    mCols2 = 3
    mFils2 = -1
    Erase Matriz2
    Set Snp = Nothing
    xCons = "Empleado Hijos"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Emp = IntText1
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils2 = Snp.RecordCount
        ReDim Matriz2(mCols2, mFils2)
        For i = 0 To mFils2 - 1
            Matriz2(0, i) = i + 1
            Matriz2(1, i) = Snp("HNombre")
            Matriz2(2, i) = Snp("HFec-Nac")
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
            Emp.Index = "Codigo"
            Emp.Seek "=", IntText1
            If Not Emp.NoMatch Then
                LlenoGrid
                Command2.Enabled = True
                Command3.Enabled = True
                Command1.Enabled = True
'                Command3D2.SetFocus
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
                r = MsgBox("¿Confirma la eliminación del ítem " & Matriz2(1, fff) & "?", 36)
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
                Text2.Text = Matriz2(1, fff)
                DateText1 = Matriz2(2, fff)
                PrendoCampos
                ApagoBotones
                Text2.SetFocus
            End If
        End If
        'LimpioVal
    End If
End Sub






Private Sub Text2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text2 <> "" Then
            Text2 = UCase(Text2)
            DateText1.SetFocus
        End If
    End If
End Sub


