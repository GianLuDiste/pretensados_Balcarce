VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form InfVal 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Informe de Valores"
   ClientHeight    =   2820
   ClientLeft      =   1140
   ClientTop       =   1350
   ClientWidth     =   4950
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
   Icon            =   "InfVal.frx":0000
   LinkTopic       =   "Form6"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2820
   ScaleWidth      =   4950
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1695
      Left            =   240
      TabIndex        =   3
      Top             =   120
      Width           =   4455
      Begin MSMask.MaskEdBox DateText1 
         Height          =   300
         Left            =   2880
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
      Begin MSMask.MaskEdBox DateText2 
         Height          =   300
         Left            =   2880
         TabIndex        =   5
         ToolTipText     =   "Rango de fechas a mostrar"
         Top             =   960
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
         Caption         =   "y fecha de vencimiento hasta el"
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
         TabIndex        =   6
         Top             =   960
         Width           =   2250
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Con fecha de emisión a partir del"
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
         TabIndex        =   4
         Top             =   480
         Width           =   2310
      End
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
      Height          =   615
      Left            =   1448
      Picture         =   "InfVal.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   2040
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
      Left            =   2528
      Picture         =   "InfVal.frx":0E44
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   2040
      Width           =   975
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
End
Attribute VB_Name = "InfVal"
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
    BorroFechaL DateText2
End Sub

Private Sub ValidoDatos()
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
        If DateValue(DateText1) > DateValue(DateText2) Then
            EncontroVal = 1
            BorroFechaL DateText2
            DateText2.SetFocus
            Exit Sub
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
    DateText1.SetFocus
End Sub

Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText1 <> "" Then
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
        If DateText2 <> "" Then
            If IsDate(DateText2) Then
                If DateValue(DateText2) < DateValue(DateText1) Then
                    BorroFechaL DateText2
                Else
                    Command3D1.SetFocus
                End If
            Else
                BorroFechaL DateText2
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
    Limpio
    Permiso = qPermisos(ByVal gbNivel, "PRV16")
End Sub

Private Sub Imprimo()
    IM.Execute "Delete * from IMPRESION"
    Set Impre = IM.OpenRecordset("IMPRESION")
    
    xCons = "Informe_Valores"
    Set Qry = DB.QueryDefs(xCons)
    Qry!FEmi = DateText1
    Qry!FVto = DateText2
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        For i = 1 To Snp.RecordCount
            Impre.AddNew
            Impre(0) = DateText1
            Impre(1) = DateText2
            Impre(2) = Snp("Fecha")
            Impre(3) = Snp("Valores_Recibidos.Numero")
            Impre(4) = Snp("Comprobante")
            Impre(5) = Snp("Det-Banco")
            Impre(6) = Snp("Fecha-Vto")
            Impre(7) = Snp("Valores_Depositados.Numero")
            If Snp("Saldo") = 0 Then
                'Depositados
                Impre(8) = "0.00"
                Impre(9) = APunto(Snp("Debitos"), gbSepDec)
            Else
                'En cartera
                Impre(8) = APunto(Snp("Debitos"), gbSepDec)
                Impre(9) = "0.00"
            End If
            Impre.Update
            If i <> Snp.RecordCount Then Snp.MoveNext
        Next i
        Listado "InfVal", CrystalReport1
    End If
End Sub

