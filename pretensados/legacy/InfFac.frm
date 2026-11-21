VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form InfFact 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Libro de Facturación"
   ClientHeight    =   2055
   ClientLeft      =   1425
   ClientTop       =   2445
   ClientWidth     =   5790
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
   HelpContextID   =   9450
   Icon            =   "InfFac.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2055
   ScaleWidth      =   5790
   StartUpPosition =   2  'CenterScreen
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
      Left            =   4680
      Picture         =   "InfFac.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   1080
      Width           =   975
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
      Left            =   4680
      Picture         =   "InfFac.frx":09CC
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   120
      Width           =   975
   End
   Begin VB.Frame Frame3D1 
      Height          =   1935
      Left            =   120
      TabIndex        =   7
      Top             =   0
      Width           =   4455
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
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   3000
         Sorted          =   -1  'True
         TabIndex        =   3
         Text            =   "Combo2"
         Top             =   1080
         Width           =   1095
      End
      Begin VB.ComboBox Combo1 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   1080
         Width           =   735
      End
      Begin MSMask.MaskEdBox DateText1 
         Height          =   300
         Left            =   1320
         TabIndex        =   0
         ToolTipText     =   "Rango de fechas a mostrar"
         Top             =   600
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
         Left            =   3000
         TabIndex        =   1
         ToolTipText     =   "Rango de fechas a mostrar"
         Top             =   600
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
      Begin VB.Label Label3 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Tipo"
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
         TabIndex        =   10
         Top             =   1080
         Width           =   315
      End
      Begin VB.Label Label5 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Sucursal"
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
         Left            =   2280
         TabIndex        =   9
         Top             =   1080
         Width           =   615
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "al"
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
         Left            =   2760
         TabIndex        =   8
         Top             =   600
         Width           =   120
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Período del"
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
         Top             =   600
         Width           =   825
      End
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
Attribute VB_Name = "InfFact"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Impre As Recordset
Dim qFac As QueryDef
Dim sFac As Recordset
Dim Sucur As Recordset

Dim Permiso As String
Private Sub Combo1_GotFocus()
    Foco Combo1
End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo1.Text = "" Then
            Combo1.SetFocus
        Else
            Combo2.SetFocus
        End If
    End If
End Sub

Private Sub Combo2_GotFocus()
    Foco Combo2
End Sub


Private Sub Combo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo2, "Sucursales", "DESCRIPCION", "CODIGO", 2, "", Sucur
        If Combo2.Tag <> "" Then Command3D1.SetFocus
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
    Unload Me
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
            If DateValue(DateText2) < DateValue(DateText1) Then
                BorroFechaL DateText2
            Else
                Combo1.SetFocus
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
        DateText1.SetFocus
    End If
End Sub

Private Sub Form_Load()
    Set Impre = IM.OpenRecordset("IMPRESION")
    Set Sucur = DB.OpenRecordset("SUCURSALES")
    Limpiar
    Combo1.AddItem "A": Combo1.AddItem "B": Combo1.AddItem "X"
    Lleno Sucur, Combo2, "Descripcion"
    
    Permiso = qPermisos(ByVal gbNivel, "FAC16")
End Sub

Private Sub Imprimir()
    IM.Execute "DELETE * FROM IMPRESION"
    Set qFac = DB.QueryDefs("Libro Facturacion")
    qFac!L = Trim(Combo1.Text)
    qFac!S = Val(Combo2.Text)
    qFac!F1 = DateText1
    qFac!F2 = DateText2
    Set sFac = qFac.OpenRecordset()
    If sFac.RecordCount <> 0 Then
        sFac.MoveFirst
        Do Until sFac.EOF
            Impre.AddNew
            Impre("0") = DateText1
            Impre("1") = DateText2
            Impre("2") = Combo1.Text
            Impre("3") = Format$(Combo2.Text, "0000")
            Impre("4") = Format$(sFac("Nro-Fac"), "00000000")
            Impre("5") = sFac("Doc")
            Impre("6") = sFac("Fecha")
            Impre("7") = sFac("Cliente")
            Impre("8") = IIf(sFac("Estado") = "A", "ANULADA", Trim(sFac("Razon-Social")))
            '01/10/04
            'Le cambio el signo a las NC y agrego la Percepción IIBB
            If sFac("Doc") = "NC" Then
                Impre("9") = APunto(sFac("Importe-Total") * (-1), gbSepDec)
                Impre("10") = APunto(sFac("Importe-Iva") * (-1), gbSepDec)
                Impre("11") = APunto(sFac("Importe-Neto") * (-1), gbSepDec)
            Else
                Impre("9") = APunto(sFac("Importe-Total"), gbSepDec)
                Impre("10") = APunto(sFac("Importe-Iva"), gbSepDec)
                Impre("11") = APunto(sFac("Importe-Neto"), gbSepDec)
            End If
            Impre("12") = APunto(sFac("Importe-IIBB"), gbSepDec)
            Impre.Update
            sFac.MoveNext
        Loop
    End If
    Listado "InfFac", CrystalReport1
End Sub


Private Sub Limpiar()
    BorroFechaL DateText1
    BorroFechaL DateText2
    
    Combo2.Text = ""
    Combo2.Tag = ""
End Sub

Private Sub ValidarDatos()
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
            EncontroVal = 1
            BorroFechaL DateText2
            DateText2.SetFocus
            Exit Sub
        End If
    End If
    If Combo1.Text = "" Then
        EncontroVal = 1
        Combo1.SetFocus
        Exit Sub
    End If
    Valido Me, Sucur, "Descripcion", Combo2.Text, "Codigo", Combo2
    If EncontroVal = 1 Then
        Combo2.Text = ""
        Combo2.Tag = ""
        Combo2.SetFocus
        Exit Sub
    End If
End Sub

