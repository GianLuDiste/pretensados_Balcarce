VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form GrafVtas 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Gráfico de Ventas"
   ClientHeight    =   2250
   ClientLeft      =   1785
   ClientTop       =   3570
   ClientWidth     =   5670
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
   HelpContextID   =   9500
   Icon            =   "GrafVtas.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2250
   ScaleWidth      =   5670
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
      Height          =   615
      Left            =   3000
      Picture         =   "GrafVtas.frx":058A
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1080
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
      Height          =   615
      Left            =   4080
      Picture         =   "GrafVtas.frx":0F8C
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1080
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
      Left            =   1560
      Sorted          =   -1  'True
      TabIndex        =   0
      Text            =   "Combo2"
      Top             =   480
      Width           =   3615
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   1560
      TabIndex        =   1
      Top             =   1050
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
      Left            =   1560
      TabIndex        =   2
      Top             =   1410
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
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo Artículo"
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
      TabIndex        =   7
      Top             =   480
      Width           =   915
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Hasta fecha"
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
      TabIndex        =   5
      Top             =   1410
      Width           =   870
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Desde fecha"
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
      TabIndex        =   6
      Top             =   1050
      Width           =   915
   End
End
Attribute VB_Name = "GrafVtas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Qry As QueryDef
Dim Snp As Recordset
Dim Impre As Recordset
Dim Tipos As Recordset

Dim Permiso As String
Private Sub Combo2_GotFocus()
    Foco Combo2
End Sub

Private Sub Combo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo2 <> "" Then
            BCombo Me, Combo2, "Tipos de Articulo", "DESCRIPCION", "CODIGO", 2, "", Tipos
            If Combo2.Tag <> "" Then DateText1.SetFocus
        End If
    End If
End Sub


Private Sub Command3D1_Click()
    If InStr(Permiso, "I") = 0 Then
        MsgBox "No tiene autorización para Imprimir", vbCritical
        Exit Sub
    End If
    EncontroVal = 0
    ValidoDatos
    If EncontroVal = 0 Then Imprimo
End Sub

Private Sub Command3D2_Click()
    Limpio
    Combo2.SetFocus
End Sub

Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText1.Text <> "__/__/____" Then
            If IsDate(DateText1) Then
                DateText2.SetFocus
            Else
                BorroFechaL DateText1
            End If
        End If
    End If
End Sub

Private Sub DateText2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText2.Text <> "__/__/____" Then
            If Not IsDate(DateText2) Then
                BorroFechaL DateText2
            Else
                If DateValue(DateText2) < DateValue(DateText1) Then
                    BorroFechaL DateText2
                Else
                    Command3D1.SetFocus
                End If
            End If
        End If
    End If
End Sub

Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Cosultar", vbCritical
        Unload Me
    Else
        Combo2.SetFocus
    End If
End Sub

Private Sub Form_Load()
    Set Tipos = DB.OpenRecordset("TIPOS DE ARTICULO")
    Set Impre = IM.OpenRecordset("IMPRESION")
    Limpio
    Lleno Tipos, Combo2, "Descripcion"
    Permiso = qPermisos(ByVal gbNivel, "FAC28")
End Sub

Private Sub Imprimo()
    IM.Execute "DELETE * FROM IMPRESION"
    ProdMes = 0
    CantX = 0
    CantAB = 0
    
    'Calculo Producción Total del período
    Set Qry = DB.QueryDefs("Total Produccion Mes")
    Qry!F1 = DateText1
    Qry!F2 = DateText2
    Qry!TA = Combo2.Tag
    Set Snp = Qry.OpenRecordset()
    If Snp.RecordCount <> 0 Then
        Snp.MoveFirst
        ProdMes = Snp("CantT")
    End If
    
    'Calculo ventas totales
    Set Qry = DB.QueryDefs("Total Ventas Mes")
    Qry!F1 = DateText1
    Qry!F2 = DateText2
    Qry!TA = Combo2.Tag
    Set Snp = Qry.OpenRecordset()
    If Snp.RecordCount <> 0 Then
        Snp.MoveFirst
        Do Until Snp.EOF
            If Snp("Letra") = "X" Then
                CantX = CantX + Snp("SumaDeCantidad")
            Else
                CantAB = CantAB + Snp("SumaDeCantidad")
            End If
            Snp.MoveNext
        Loop
    End If
    '-----------
    Impre.AddNew
    Impre("0") = Combo2.Text
    Impre("1") = ProdMes
    Impre("2") = "Ventas a terceros"
    Impre("3") = CantAB
    Impre("4") = DateText1
    Impre("5") = DateText2
    Impre.Update
    Impre.AddNew
    Impre("0") = Combo2.Text
    Impre("1") = ProdMes
    Impre("2") = "Consumo interno"
    Impre("3") = CantX
    Impre("4") = DateText1
    Impre("5") = DateText2
    Impre.Update
    '-----------
    Listado "GrafVtas", CrystalReport1
End Sub

Private Sub Limpio()
    Combo2.Text = "": Combo2.Tag = ""
    BorroFechaL DateText1
    BorroFechaL DateText2
End Sub

Private Sub ValidoDatos()
    Valido Me, Tipos, "Descripcion", Combo2.Text, "Codigo", Combo2
    If EncontroVal = 1 Then
        Combo2.Text = "": Combo2.Tag = ""
        Combo2.SetFocus
        Exit Sub
    End If
    If Not IsDate(DateText1) Then
        EncontroVal = 1
        BorroFechaL DateText1
        DateText1.SetFocus
        Exit Sub
    End If
    If Not IsDate(DateText2) Then
        EncontroVal = 1
        BorroFechaL DateText2
        DateText2.SetFocus
        Exit Sub
    Else
        If DateValue(DateText2) < DateValue(DateText1) Then
            BorroFechaL DateText2
            EncontroVal = 1
            DateText2.SetFocus
            Exit Sub
        End If
    End If
End Sub

