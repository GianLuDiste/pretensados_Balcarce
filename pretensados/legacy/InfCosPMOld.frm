VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#4.6#0"; "CRYSTL32.OCX"
Begin VB.Form InfCosPM 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Informe de Costo de Producción Mensual"
   ClientHeight    =   2790
   ClientLeft      =   1095
   ClientTop       =   1485
   ClientWidth     =   6345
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
   Icon            =   "InfCosPM.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2790
   ScaleWidth      =   6345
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
      Left            =   3240
      Picture         =   "InfCosPM.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1800
      Width           =   1095
   End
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
      Left            =   2032
      Picture         =   "InfCosPM.frx":074C
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   1800
      Width           =   1095
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   720
      Top             =   2160
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   262150
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   1800
      TabIndex        =   2
      Top             =   720
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   529
      _Version        =   327680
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
      Left            =   4320
      TabIndex        =   3
      Top             =   720
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   529
      _Version        =   327680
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
   Begin VB.Label Label3 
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
      Left            =   720
      TabIndex        =   5
      Top             =   720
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
      Left            =   3240
      TabIndex        =   4
      Top             =   720
      Width           =   870
   End
End
Attribute VB_Name = "InfCosPM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Impre As Recordset
Dim Qry As QueryDef
Dim Snp As Recordset


Dim Permiso As String

Private Sub Command3D1_Click()
        If InStr(Permiso, "I") = 0 Then
            MsgBox "No tiene autorización para Imprimir", vbCritical
            Exit Sub
        End If
    
    EncontroVal = 0
    Call ValidoDatos
    If EncontroVal = 0 Then Call Imprimo
End Sub

Private Sub Command3D2_Click()
    Unload Me
End Sub


Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText1.Text <> "__/__/____" Then
            If IsDate(DateText1) Then
                DateText2.SetFocus
            Else
                Call BorroFechaL(DateText1)
            End If
        End If
    End If
End Sub


Private Sub DateText2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText2.Text <> "__/__/____" Then
            If Not IsDate(DateText2) Then
                Call BorroFechaL(DateText2)
            Else
                If DateValue(DateText2) < DateValue(DateText1) Then
                    Call BorroFechaL(DateText2)
                Else
                    Command3D1.SetFocus
                End If
            End If
        End If
    End If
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
    Call CentraForm(Me)
    Set Impre = IM.OpenTable("IMPRESION")
    Call Limpio
    Permiso = qPermisos(ByVal gbNivel, "PRO08")
End Sub

Private Sub Imprimo()
    Screen.MousePointer = 11
    IM.Execute "DELETE * FROM IMPRESION"
    Set Snp = Nothing
    
    xCons = "Costo Produccion Mes"
    Set Qry = DB.QueryDefs(xCons)
    'Qry!Me = Combo12.Tag
    'Qry!An = Text1
    Qry!F1 = DateText1
    Qry!F2 = DateText2
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveFirst
        Do Until Snp.EOF
            Impre.AddNew
            'Impre(0) = Combo12.Text & " " & Text1
            Impre(0) = DateText1 & " al " & DateText2
            Impre(1) = Snp("Descripcion")
            Impre(2) = Snp("Identificacion")
            Impre(3) = Snp("SumaDeCant-T1")
            Impre(4) = Snp("SumaDeCant-T2")
            Impre(5) = Snp("SumaDeCant-T3")
            Impre(6) = Snp("SumaDeCant-T4")
            Impre(7) = Snp("CantT")
            Impre(8) = Snp("PrimeroDeCosto")
            Impre(9) = Snp("CosTot")
            Impre.Update
            Snp.MoveNext
        Loop
        Screen.MousePointer = 0
      
        Call Listado("InfCosPM", CrystalReport1)
    End If
End Sub
Private Sub Limpio()
    Call BorroFechaL(DateText1)
    Call BorroFechaL(DateText2)
End Sub

Private Sub ValidoDatos()
End Sub


