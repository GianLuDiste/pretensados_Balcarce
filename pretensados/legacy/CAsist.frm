VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form CAsist 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Control de Asistencia"
   ClientHeight    =   6405
   ClientLeft      =   300
   ClientTop       =   1080
   ClientWidth     =   7995
   HelpContextID   =   120
   Icon            =   "CAsist.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   7995
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Caption         =   "Grabar"
      Height          =   615
      Left            =   4560
      Picture         =   "CAsist.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   14
      ToolTipText     =   "Guardar los cambios"
      Top             =   120
      Width           =   930
   End
   Begin VB.CommandButton Command3D2 
      Appearance      =   0  'Flat
      Caption         =   "Cancelar"
      Height          =   615
      Left            =   5520
      Picture         =   "CAsist.frx":04C3
      Style           =   1  'Graphical
      TabIndex        =   13
      ToolTipText     =   "Cancelar las modificaciones"
      Top             =   120
      Width           =   930
   End
   Begin VB.CommandButton Command3D3 
      Appearance      =   0  'Flat
      Caption         =   "&Asist. mes"
      Height          =   615
      Left            =   6480
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   120
      Width           =   1095
   End
   Begin MSDBGrid.DBGrid DBGrid1 
      Height          =   4215
      Left            =   240
      OleObjectBlob   =   "CAsist.frx":07CD
      TabIndex        =   1
      Top             =   840
      Width           =   7425
   End
   Begin VB.Frame Frame1 
      Height          =   1095
      Left            =   240
      TabIndex        =   2
      Top             =   5040
      Width           =   7455
      Begin VB.TextBox Text3 
         Height          =   285
         Left            =   5160
         Locked          =   -1  'True
         MaxLength       =   100
         TabIndex        =   10
         Text            =   "Text3"
         Top             =   480
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Height          =   285
         Left            =   360
         MaxLength       =   100
         TabIndex        =   9
         Text            =   "Text1"
         Top             =   480
         Width           =   495
      End
      Begin VB.TextBox Text2 
         Height          =   285
         Left            =   960
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   8
         Text            =   "Text2"
         Top             =   480
         Width           =   4095
      End
      Begin VB.TextBox Text4 
         Height          =   285
         Left            =   6000
         MaxLength       =   5
         TabIndex        =   7
         Text            =   "Text4"
         Top             =   480
         Width           =   975
      End
      Begin VB.Label Label3 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Asist."
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   6240
         TabIndex        =   6
         Top             =   240
         Width           =   375
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Turno"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   5280
         TabIndex        =   5
         Top             =   240
         Width           =   420
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Empleado"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   1560
         TabIndex        =   4
         Top             =   240
         Width           =   705
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "#"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   600
         TabIndex        =   3
         Top             =   240
         Width           =   105
      End
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   840
      TabIndex        =   0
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
   Begin VB.Label Label7 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   240
      TabIndex        =   11
      Top             =   240
      Width           =   450
   End
End
Attribute VB_Name = "CAsist"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Asis As Recordset
Dim Qry As QueryDef
Dim Snp As Recordset

Dim Permiso As String
Private Sub Limpio()
    DateText1 = Date
    mCols = 5
    mFils = -1
    Erase Matriz
    DBGrid1.Enabled = False
    DBGrid1.Refresh
    LimpioIt
End Sub

Private Sub LimpioIt()
    Text1 = ""
    Text2 = ""
    Text3 = ""
    Text4 = ""
    Text2.Enabled = False
    Text3.Enabled = False
    Text4.Enabled = False
End Sub



Private Sub Command3D1_Click()
    If InStr(Permiso, "M") = 0 Then
        MsgBox "No tiene autorización para Modificar", vbCritical
        Exit Sub
    End If
    
    If IsDate(DateText1) Then
        r = 1
        If Weekday(DateText1) = 1 Then
            r = MsgBox("Se ha seleccionado un día DOMINGO. ¿Continúa?", vbOKCancel)
        End If
        If r = 1 Then
            Asis.Index = "Fecha+Emp"
            For i = 0 To mFils - 1
                Asis.Seek "=", DateText1, Matriz(1, i)
                If Asis.NoMatch Then
                    Asis.AddNew
                    Asis("Fecha") = DateText1
                    Asis("Empleado") = Matriz(1, i)
                Else
                    Asis.Edit
                End If
                Asis("Asist") = Matriz(4, i)
                Asis.Update
            Next i
            Command3D2_Click
        Else
            Command3D2_Click
        End If
    Else
        BorroFechaL DateText1
        DateText1.SetFocus
    End If
End Sub

Private Sub Command3D2_Click()
    Limpio
    DateText1.SetFocus
End Sub


Private Sub Command3D3_Click()
    InfAMes.Show 1
End Sub
Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateText1) Then
            LlenoGrid
            Text1.SetFocus
        Else
            BorroFechaL DateText1
        End If
    End If
End Sub


Private Sub DBGrid1_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    LeoDatosM ByVal RowBuf, StartLocation, ByVal ReadPriorRows, Matriz, mFils
End Sub


Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Consultar", vbCritical
        Unload Me
    Else
        DateText1.SetFocus
    End If
End Sub

Private Sub Form_Load()
    Set Asis = DB.OpenRecordset("ASISTENCIAS")
    Limpio
    
    Permiso = qPermisos(ByVal gbNivel, "PER02")
End Sub

Sub LlenoGrid()
    Screen.MousePointer = 11
    mCols = 5
    mFils = -1
    Erase Matriz
    Set Snp = Nothing
    
    'Primero busco si hay alguno cargado, porque si no anda mal
    Asis.Index = "Fecha"
    Asis.Seek "=", DateText1
    If Asis.NoMatch Then
        'No hay ninguno. Traigo lista de empleados
        xCons = "Lista Empleados"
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
                Matriz(3, i) = Snp("Turno")
                Matriz(4, i) = "P"
                If i < mFils - 1 Then Snp.MoveNext
            Next i
        End If
    Else
        Asis.Index = "Fecha+Emp"
        'Traigo lista de empleados
        xCons = "Lista Empleados"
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
                Matriz(3, i) = IIf(IsNull(Snp("Turno")), "", Snp("Turno"))
                'Busco asistencia
                Asis.Seek "=", DateText1, Snp("Codigo")
                If Not Asis.NoMatch Then Matriz(4, i) = IIf(IsNull(Asis("Asist")), "", Asis("Asist"))
                                
                If i < mFils - 1 Then Snp.MoveNext
            Next i
        End If
    End If
    DBGrid1.Enabled = True
    DBGrid1.Refresh
    Screen.MousePointer = 0
End Sub




Private Sub Form_Unload(Cancel As Integer)
    Erase Matriz
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Not IsNumeric(Text1) Then
            Text1 = ""
        Else
            If Val(Text1) <= 0 Then
                Text1 = ""
            Else
                X = Val(Text1) - 1
                If X >= mFils Then
                    Text1 = ""
                Else
                    Text2 = Matriz(2, X)
                    Text3 = Matriz(3, X)
                    Text4 = Matriz(4, X)
                    Text2.Enabled = True
                    Text3.Enabled = True
                    Text4.Enabled = True
                    Text4.SetFocus
                End If
            End If
        End If
    End If
End Sub


Private Sub Text3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Not IsNumeric(Text3) Then
            Text3 = ""
        Else
            Text4.SetFocus
        End If
    End If
End Sub


Private Sub Text4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text4 = UCase$(Text4)
        '----- Subo línea ------
        X = Val(Text1) - 1
        Matriz(4, X) = Trim(Text4)
        '------------------------
        LimpioIt
        DBGrid1.Refresh
        Text1.SetFocus
    End If
End Sub



