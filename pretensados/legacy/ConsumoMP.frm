VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form ConsumoMP 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consumo Diario de Materiales"
   ClientHeight    =   6405
   ClientLeft      =   300
   ClientTop       =   1080
   ClientWidth     =   7065
   HelpContextID   =   120
   Icon            =   "ConsumoMP.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   7065
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command3D2 
      Appearance      =   0  'Flat
      Cancel          =   -1  'True
      Height          =   550
      Left            =   5880
      Picture         =   "ConsumoMP.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   120
      Width           =   540
   End
   Begin MSDBGrid.DBGrid DBGrid1 
      Height          =   5295
      Left            =   240
      OleObjectBlob   =   "ConsumoMP.frx":0A78
      TabIndex        =   2
      Top             =   840
      Width           =   6585
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   1560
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
      Left            =   960
      TabIndex        =   3
      Top             =   240
      Width           =   450
   End
End
Attribute VB_Name = "ConsumoMP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Snp As Recordset
Dim Permiso As String
Private Sub Limpio()
    DateText1 = Date
    mCols = 4
    mFils = -1
    Erase Matriz
    DBGrid1.Enabled = False
    DBGrid1.Refresh
End Sub




Private Sub Command3D2_Click()
    Limpio
    DateText1.SetFocus
End Sub


Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateText1) Then
            LlenoGrid
            Command3D2.SetFocus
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
    Limpio
    Permiso = qPermisos(ByVal gbNivel, "MAT05")

End Sub

Sub LlenoGrid()
    Screen.MousePointer = 11
    mCols = 4
    mFils = -1
    Erase Matriz
    Set Snp = Nothing
    
    xSQL = "Select Material, Descripcion, Cantidad, Stock_MP_Mov.IdUnidad From (Stock_MP_Mov " _
        & "left join Materiales on Stock_MP_Mov.Material = Materiales.Codigo) where Tipo_Mov = 'P' and DateValue(Fecha) = DateValue('" & DateText1.Text & "')"
    Set Snp = DB.OpenRecordset(xSQL)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils = Snp.RecordCount
        ReDim Matriz(mCols, mFils)
        For i = 0 To mFils - 1
            Matriz(0, i) = i + 1
            Matriz(1, i) = Snp("Material")
            Matriz(2, i) = Snp("Descripcion")
            Matriz(3, i) = Snp("Cantidad") * (-1) & "   " & Snp("IdUnidad")
            If i < mFils - 1 Then Snp.MoveNext
        Next i
    End If
    DBGrid1.Enabled = True
    DBGrid1.Refresh
    Screen.MousePointer = 0
End Sub




Private Sub Form_Unload(Cancel As Integer)
    Erase Matriz
End Sub












