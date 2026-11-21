VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form SNetos 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Saldos netos"
   ClientHeight    =   5040
   ClientLeft      =   1140
   ClientTop       =   1350
   ClientWidth     =   3585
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
   Icon            =   "SNetos.frx":0000
   LinkTopic       =   "Form6"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5040
   ScaleWidth      =   3585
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
      Height          =   780
      Left            =   765
      Picture         =   "SNetos.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   4080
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
      Height          =   780
      Left            =   1845
      Picture         =   "SNetos.frx":0E44
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   4080
      Width           =   975
   End
   Begin VB.Frame Frame1 
      Height          =   3615
      Left            =   360
      TabIndex        =   8
      Top             =   240
      Width           =   2955
      Begin VB.OptionButton Option6 
         Caption         =   "en Gestión Judicial"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   720
         TabIndex        =   5
         Top             =   2160
         Width           =   1965
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Incluir movimiento interno"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   360
         TabIndex        =   7
         Top             =   3000
         Width           =   2295
      End
      Begin VB.OptionButton Option5 
         Caption         =   "Todos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   720
         TabIndex        =   6
         Top             =   2520
         Width           =   1365
      End
      Begin VB.OptionButton Option4 
         Caption         =   "Baja"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   720
         TabIndex        =   4
         Top             =   1920
         Width           =   1365
      End
      Begin VB.OptionButton Option3 
         Caption         =   "Incobrables"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   720
         TabIndex        =   3
         Top             =   1680
         Width           =   1365
      End
      Begin VB.OptionButton Option2 
         Caption         =   "Morosos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   720
         TabIndex        =   2
         Top             =   1440
         Width           =   1335
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Normales"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   720
         TabIndex        =   1
         Top             =   1200
         Width           =   1215
      End
      Begin MSMask.MaskEdBox DateText1 
         Height          =   300
         Left            =   1320
         TabIndex        =   0
         ToolTipText     =   "Rango de fechas a mostrar"
         Top             =   480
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
         Caption         =   "Alcance:"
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
         TabIndex        =   10
         Top             =   960
         Width           =   630
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "A la fecha :"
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
         TabIndex        =   9
         Top             =   480
         Width           =   810
      End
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
Attribute VB_Name = "SNetos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Qry As QueryDef
Dim Snp As Recordset
Dim Impre As Recordset

Dim Permiso As String
Private Sub Limpio()
    BorroFechaL DateText1
End Sub

Private Sub ValidoDatos()
    If Not IsDate(DateText1) Then
        EncontroVal = 1
        BorroFechaL DateText1
        DateText1.SetFocus
        Exit Sub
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
    DateText1.SetFocus
End Sub

Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText1 <> "" Then
            If IsDate(DateText1) Then
                Command3D1.SetFocus
            Else
                BorroFechaL DateText1
            End If
        End If
    End If
End Sub



Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Cosultar", vbCritical
        Unload Me
    Else
        DateText1.SetFocus
    End If
End Sub

Private Sub Form_Load()
    Limpio
    Permiso = qPermisos(ByVal gbNivel, "FAC21")
End Sub

Private Sub Imprimo()
    IM.Execute "Delete * from IMPRESION"
    Set Impre = Nothing
    Set Impre = IM.OpenRecordset("IMPRESION")
    
    Est = "N"
    If Option1.Value = True Then Estado = "N"
    If Option2.Value = True Then Estado = "M"
    If Option3.Value = True Then Estado = "I"
    If Option4.Value = True Then Estado = "B"
    If Option6.Value = True Then Estado = "J"
    If Option5.Value = True Then Estado = "*"
    
    If Check1.Value = 1 Then
        xCons = "Saldos Netos"
    Else
        xCons = "Saldos Netos no X"
    End If
    Set Qry = DB.QueryDefs(xCons)
    Qry!Fec = DateText1
    Qry!Est = Estado
        
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        For i = 1 To Snp.RecordCount
            If CDbl(Snp("SumaDeDebitos")) - CDbl(Snp("SumaDeCreditos")) <> 0 Then
                Impre.AddNew
                Impre(0) = DateText1
                Impre(1) = Snp("PrimeroDeRazon-Social")
                'Impre(2) = Format(Snp("SumaDeImporte"), "Fixed")
                'Impre(2) = APunto(CDbl(Snp("SumaDeDebitos")) - CDbl(Snp("SumaDeCreditos")), gbSepDec)
                Impre(2) = APunto(Format(CDbl(Snp("SumaDeDebitos")) - CDbl(Snp("SumaDeCreditos")), "Fixed"), gbSepDec)
                Impre(3) = Snp("Mov_Int")
                Impre.Update
            End If
            If i <> Snp.RecordCount Then Snp.MoveNext
        Next i
        'Modificado 19/10/05
        'para que no tire el total en hoja aparte
        If Check1.Value = 1 Then
            Listado "SNetos_MI", CrystalReport1
        Else
            Listado "SNetos", CrystalReport1
        End If
    End If
End Sub

