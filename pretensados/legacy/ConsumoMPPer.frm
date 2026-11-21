VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form ConsumoMPPer 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consumo de Materiales valorizado"
   ClientHeight    =   6345
   ClientLeft      =   300
   ClientTop       =   1080
   ClientWidth     =   9150
   HelpContextID   =   120
   Icon            =   "ConsumoMPPer.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6345
   ScaleWidth      =   9150
   StartUpPosition =   2  'CenterScreen
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   3840
      Top             =   2760
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
      WindowShowSearchBtn=   -1  'True
   End
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Height          =   560
      Left            =   7800
      Picture         =   "ConsumoMPPer.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Imprimir"
      Top             =   120
      Width           =   560
   End
   Begin VB.CommandButton Command3D2 
      Appearance      =   0  'Flat
      Cancel          =   -1  'True
      Height          =   560
      Left            =   7200
      Picture         =   "ConsumoMPPer.frx":07CB
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Ver"
      Top             =   120
      Width           =   560
   End
   Begin MSDBGrid.DBGrid DBGrid1 
      Height          =   5295
      Left            =   240
      OleObjectBlob   =   "ConsumoMPPer.frx":0B07
      TabIndex        =   4
      Top             =   840
      Width           =   8715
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
   Begin MSMask.MaskEdBox DateText2 
      Height          =   300
      Left            =   3600
      TabIndex        =   1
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
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "hasta"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   3000
      TabIndex        =   6
      Top             =   240
      Width           =   390
   End
   Begin VB.Label Label7 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Desde"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   960
      TabIndex        =   5
      Top             =   240
      Width           =   465
   End
End
Attribute VB_Name = "ConsumoMPPer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Snp As Recordset
Dim Permiso As String
Dim Impre As Recordset
Private Sub Imprimir()
    IM.Execute "DELETE * FROM IMPRESION"
    
    xSQL = "SELECT Stock_MP_Mov.MATERIAL, First(Materiales.DESCRIPCION) AS PrimeroDeDESCRIPCION, " _
        & "Sum(Stock_MP_Mov.CANTIDAD) AS SumaDeCANTIDAD, Stock_MP_Mov.IDUNIDAD, First(Materiales.Pcio_Costo) AS PrimeroDePcio_Costo " _
        & "FROM Stock_MP_Mov LEFT JOIN Materiales ON Stock_MP_Mov.MATERIAL = Materiales.CODIGO " _
        & "WHERE Stock_MP_Mov.TIPO_MOV='P' AND DateValue([Fecha]) >= DateValue('" & DateText1.Text & "') And DateValue([Fecha]) <= DateValue('" & DateText2.Text & "') " _
        & "GROUP BY Stock_MP_Mov.MATERIAL, Stock_MP_Mov.IDUNIDAD "
    
    Set Snp = DB.OpenRecordset(xSQL)
    If Snp.RecordCount > 0 Then
        Snp.MoveFirst
        Do Until Snp.EOF
            Impre.AddNew
            Impre("0") = DateText1
            Impre("1") = DateText2
            Impre("2") = Snp("PrimeroDeDescripcion")
            Impre("3") = APunto(Format(Snp("SumaDeCantidad") * (-1), "Fixed"), gbSepDec) & " " & Snp("IdUnidad")
            Impre("4") = APunto(Snp("PrimeroDePcio_Costo"), gbSepDec)
            Impre("5") = APunto(Snp("SumaDeCantidad") * Snp("PrimeroDePcio_Costo") * (-1), gbSepDec)
            Impre.Update
                        
            Snp.MoveNext
        Loop
    End If
    Listado "InfConsMP", CrystalReport1
End Sub

Private Sub Limpio()
    BorroFechaL DateText1
    BorroFechaL DateText2
    mCols = 6
    mFils = -1
    Erase Matriz
    DBGrid1.Enabled = False
    DBGrid1.Refresh
End Sub




Private Sub Command3D1_Click()
    If InStr(Permiso, "I") = 0 Then
        MsgBox "No tiene autorización para Imprimir", vbCritical
        Exit Sub
    End If
    
    Imprimir
End Sub

Private Sub Command3D2_Click()
    Limpio
    DateText1.SetFocus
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
            LlenoGrid
            Command3D2.SetFocus
        Else
            BorroFechaL DateText2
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
    
    Set Impre = IM.OpenRecordset("IMPRESION")
    
    Permiso = qPermisos(ByVal gbNivel, "MAT05")

End Sub

Sub LlenoGrid()
    Screen.MousePointer = 11
    mCols = 6
    mFils = -1
    Erase Matriz
    Set Snp = Nothing
    
    xSQL = "SELECT Stock_MP_Mov.MATERIAL, First(Materiales.DESCRIPCION) AS PrimeroDeDESCRIPCION, " _
        & "Sum(Stock_MP_Mov.CANTIDAD) AS SumaDeCANTIDAD, Stock_MP_Mov.IDUNIDAD, First(Materiales.Pcio_Costo) AS PrimeroDePcio_Costo " _
        & "FROM Stock_MP_Mov LEFT JOIN Materiales ON Stock_MP_Mov.MATERIAL = Materiales.CODIGO " _
        & "WHERE Stock_MP_Mov.TIPO_MOV='P' AND DateValue([Fecha]) >= DateValue('" & DateText1.Text & "') And DateValue([Fecha]) <= DateValue('" & DateText2.Text & "') " _
        & "GROUP BY Stock_MP_Mov.MATERIAL, Stock_MP_Mov.IDUNIDAD "
                
    Set Snp = DB.OpenRecordset(xSQL)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils = Snp.RecordCount
        ReDim Matriz(mCols, mFils)
        For i = 0 To mFils - 1
            Matriz(0, i) = i + 1
            Matriz(1, i) = Snp("Material")
            Matriz(2, i) = Snp("PrimeroDeDescripcion")
            Matriz(3, i) = Snp("SumaDeCantidad") * (-1) & "   " & Snp("IdUnidad")
            Matriz(4, i) = Snp("PrimeroDePcio_Costo")
            Matriz(5, i) = Snp("SumaDeCantidad") * Snp("PrimeroDePcio_Costo") * (-1)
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












