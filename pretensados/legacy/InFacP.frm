VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form InFacP 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Facturas Recibidas"
   ClientHeight    =   3030
   ClientLeft      =   1425
   ClientTop       =   2445
   ClientWidth     =   4815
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
   Icon            =   "InFacP.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   3030
   ScaleWidth      =   4815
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
      Left            =   3720
      Picture         =   "InFacP.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1440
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
      Left            =   3720
      Picture         =   "InFacP.frx":09CC
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   480
      Width           =   975
   End
   Begin VB.Frame Frame3D1 
      Height          =   2775
      Left            =   120
      TabIndex        =   5
      Top             =   0
      Width           =   3495
      Begin VB.Frame Frame1 
         Caption         =   " Ordenamiento "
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
         Left            =   360
         TabIndex        =   9
         Top             =   1800
         Width           =   2775
         Begin VB.OptionButton Option4 
            Caption         =   "&Fecha"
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
            Left            =   1560
            TabIndex        =   11
            Top             =   360
            Width           =   975
         End
         Begin VB.OptionButton Option3 
            Caption         =   "&Proveedor"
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
            TabIndex        =   10
            Top             =   360
            Width           =   1215
         End
      End
      Begin VB.OptionButton Option2 
         Caption         =   "por fecha &Recepción"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   1920
         TabIndex        =   8
         Top             =   1200
         Width           =   1215
      End
      Begin VB.OptionButton Option1 
         Caption         =   "por fecha &Emisión"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   600
         TabIndex        =   7
         Top             =   1200
         Width           =   1215
      End
      Begin MSMask.MaskEdBox DateText1 
         Height          =   300
         Left            =   600
         TabIndex        =   0
         ToolTipText     =   "Rango de fechas a mostrar"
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
      Begin MSMask.MaskEdBox DateText2 
         Height          =   300
         Left            =   1920
         TabIndex        =   1
         ToolTipText     =   "Rango de fechas a mostrar"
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
         Left            =   1920
         TabIndex        =   6
         Top             =   480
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
         Left            =   600
         TabIndex        =   4
         Top             =   480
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
Attribute VB_Name = "InFacP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Impre As Recordset
Dim qFac As QueryDef
Dim sFac As Recordset

Dim Permiso As String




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
                Command3D1.SetFocus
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
    End If
    DateText1.SetFocus
End Sub

Private Sub Form_Load()
    Set Impre = IM.OpenRecordset("IMPRESION")
    Limpio
    Permiso = qPermisos(ByVal gbNivel, "PRV10")
End Sub

Private Sub Imprimo()
    IM.Execute "DELETE * FROM IMPRESION"
    If Option1.Value = True Then
        If Option3.Value = True Then
            Set qFac = DB.QueryDefs("Libro Fact Prv")
        Else
            Set qFac = DB.QueryDefs("Libro Fact Prv x fec")
        End If
    Else
        If Option3.Value = True Then
            Set qFac = DB.QueryDefs("Libro Fact Prv x Recep")
        Else
            Set qFac = DB.QueryDefs("Libro Fact Prv x Recep x fec")
        End If
    End If
    qFac!F1 = DateText1
    qFac!F2 = DateText2
    Set sFac = qFac.OpenRecordset()
    If sFac.RecordCount <> 0 Then
        sFac.MoveFirst
        Do Until sFac.EOF
            Impre.AddNew
            Impre("0") = DateText1
            Impre("1") = DateText2
            Impre("2") = sFac("Letra")
            Impre("3") = Format$(sFac("Sucursal"), "0000")
            Impre("4") = Format$(sFac("Nro-Fac"), "00000000")
            Impre("5") = sFac("Doc")
            Impre("16") = sFac("Cuit")
            If Option1.Value = True Then
                Impre("6") = sFac("Fecha")
            Else
                Impre("6") = sFac("Fecha_Recep")
            End If
            Impre("7") = sFac("Proveedor")
            Impre("8") = sFac("Razon-Social")
            If sFac("Doc") = "NCP" Then
                Impre("9") = APunto(sFac("Importe-Neto") * (-1), gbSepDec)
                Impre("10") = APunto(sFac("Importe-Total") * (-1), gbSepDec)
                Impre("11") = APunto(sFac("Importe-IVA") * (-1), gbSepDec)
                Impre("12") = APunto(sFac("Importe-IVA27") * (-1), gbSepDec)
                Impre("13") = APunto(sFac("Percep_IIBB") * (-1), gbSepDec)
                Impre("14") = APunto(sFac("Percep_IVA") * (-1), gbSepDec)
                Impre("15") = APunto(sFac("Cptos_No_Grav") * (-1), gbSepDec)
            Else
                Impre("9") = APunto(sFac("Importe-Neto"), gbSepDec)
                Impre("10") = APunto(sFac("Importe-Total"), gbSepDec)
                Impre("11") = APunto(sFac("Importe-IVA"), gbSepDec)
                Impre("12") = APunto(sFac("Importe-IVA27"), gbSepDec)
                Impre("13") = APunto(sFac("Percep_IIBB"), gbSepDec)
                Impre("14") = APunto(sFac("Percep_IVA"), gbSepDec)
                Impre("15") = APunto(sFac("Cptos_No_Grav"), gbSepDec)
            End If
            Impre.Update
            sFac.MoveNext
        Loop
    End If
    If Option3.Value = True Then
        Listado "InFacP", CrystalReport1
    Else
        Listado "InFacPf", CrystalReport1
    End If
End Sub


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
        If DateValue(DateText2) < DateValue(DateText1) Then
            EncontroVal = 1
            BorroFechaL DateText2
            DateText2.SetFocus
            Exit Sub
        End If
    End If
End Sub

