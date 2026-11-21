VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form InfMovMP 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Informe de movimiento de materiales"
   ClientHeight    =   2370
   ClientLeft      =   1095
   ClientTop       =   1485
   ClientWidth     =   6000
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
   HelpContextID   =   9550
   Icon            =   "InfMovMP.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2370
   ScaleWidth      =   6000
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command3D1 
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
      Height          =   855
      Left            =   3120
      Picture         =   "InfMovMP.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   960
      Width           =   975
   End
   Begin VB.CommandButton Command3D2 
      Appearance      =   0  'Flat
      Caption         =   "&Cancelar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   4200
      Picture         =   "InfMovMP.frx":0E44
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   960
      Width           =   975
   End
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
      Height          =   315
      Left            =   1680
      Sorted          =   -1  'True
      TabIndex        =   0
      Text            =   "Combo2"
      Top             =   480
      Width           =   3615
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   1665
      TabIndex        =   1
      ToolTipText     =   "Rango de fechas a mostrar"
      Top             =   1080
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
      Left            =   1680
      TabIndex        =   2
      ToolTipText     =   "Rango de fechas a mostrar"
      Top             =   1440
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
      DiscardSavedData=   -1  'True
      PrintFileLinesPerPage=   60
      WindowShowRefreshBtn=   -1  'True
   End
   Begin VB.Label Label7 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo Movim.:"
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
      Top             =   480
      Width           =   915
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha fin"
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
      Left            =   585
      TabIndex        =   4
      Top             =   1440
      Width           =   660
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha inicio"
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
      TabIndex        =   3
      Top             =   1080
      Width           =   855
   End
End
Attribute VB_Name = "InfMovMP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim tMot As Recordset
Dim Qry As QueryDef
Dim Snp As Recordset
Dim Impre As Recordset

Dim Permiso As String



Private Sub Combo2_GotFocus()
    Foco Combo2
End Sub

Private Sub Combo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo2.Text <> "" Then
            BCombo Me, Combo2, "Motivos_Stock_MP", "Descripcion", "IdMotivo", 2, "", tMot
            If Combo2.Tag <> "" Then DateText1.SetFocus
        Else
            Combo2.Text = "(Todos)"
            Combo2.Tag = "*"
            DateText1.SetFocus
        End If
    End If
End Sub

Private Sub Command3D1_Click()
    If InStr(Permiso, "I") = 0 Then
        MsgBox "No tiene autorización para Imprimir", vbCritical
        Exit Sub
    End If
    EncontroVal = 0
    ValidarDatos
    If EncontroVal = 0 Then Imprimir
End Sub

Private Sub Command3D2_Click()
    Limpiar
    DateText1.SetFocus
End Sub



Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateText1.Text) Then
            DateText2.SetFocus
        Else
            BorroFechaL DateText1
        End If
    End If
End Sub

Private Sub DateText2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateText2.Text) Then
            If DateValue(DateText2.Text) >= DateValue(DateText1.Text) Then
                Command3D1.SetFocus
            Else
                BorroFechaL DateText2
            End If
        Else
            BorroFechaL DateText2
        End If
    End If
End Sub


Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Consultar", vbCritical
        Unload Me
    Else
        Combo2.SetFocus
    End If
End Sub

Private Sub Form_Load()
    Set Impre = IM.OpenRecordset("IMPRESION")
    
    Set tMot = DB.OpenRecordset("Motivos_Stock_MP")
    Lleno tMot, Combo2, "Descripcion"

    Limpiar
    Permiso = qPermisos(ByVal gbNivel, "FAC20") 'Revisar
End Sub

Private Sub Imprimir()
    IM.Execute "DELETE * FROM IMPRESION"
    Set Impre = IM.OpenRecordset("IMPRESION")
    
    Set Qry = DB.QueryDefs("Stock_Movimientos_MP")
    Qry!Mot = Combo2.Tag
    Qry!Fd = DateText1
    Qry!Fh = DateText2
    
    Set Snp = Qry.OpenRecordset()
    If Snp.RecordCount <> 0 Then
        Snp.MoveFirst
        Do Until Snp.EOF
            Impre.AddNew
            Impre("0") = DateText1
            Impre("1") = DateText2
            Impre("2") = Snp("Motivos_Stock_MP.Descripcion")
            Impre("3") = Snp("Fecha")
            Impre("4") = Snp("Materiales.Descripcion")
            Cantidad = IIf(Snp("Sentido") = "E", Abs(Snp("Cant")), Abs(Snp("Cant")) * (-1))
            Impre("5") = Cantidad
            Select Case Snp("Tipo_Mov")
                Case "O"
                    Impre("6") = Snp("IdRem_Obra")
                Case "V"
                    Impre("6") = Snp("IdRem_Vta")
                Case "R"
                    Impre("6") = Snp("Remito")
            End Select
            Impre("7") = Snp("Lote_Prod")
            Impre.Update
            Snp.MoveNext
        Loop
    End If
    Listado "InfMovMP", CrystalReport1
   
End Sub

Private Sub Limpiar()
    BorroFechaL DateText1
    BorroFechaL DateText2
End Sub

Private Sub ValidarDatos()
End Sub

