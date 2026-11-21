VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form InfEntM 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Informe de Entregas Pendientes por fecha"
   ClientHeight    =   3465
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5700
   HelpContextID   =   310
   Icon            =   "InfEntM.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3465
   ScaleWidth      =   5700
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Appearance      =   0  'Flat
      Caption         =   "&Imprimir"
      Height          =   735
      Left            =   1710
      Picture         =   "InfEntM.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   2400
      Width           =   1095
   End
   Begin VB.CommandButton Command2 
      Appearance      =   0  'Flat
      Caption         =   "&Cancelar"
      Height          =   735
      Left            =   2895
      Picture         =   "InfEntM.frx":0E44
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   2400
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   1800
      Width           =   5295
      Begin VB.OptionButton Option2 
         Caption         =   "&Sin Valorizar"
         Height          =   255
         Left            =   3000
         TabIndex        =   6
         Top             =   0
         Width           =   1335
      End
      Begin VB.OptionButton Option1 
         Caption         =   "&Valorizado"
         Height          =   255
         Left            =   1320
         TabIndex        =   5
         Top             =   0
         Width           =   1215
      End
   End
   Begin VB.ComboBox Combo8 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1174
      Sorted          =   -1  'True
      TabIndex        =   0
      Text            =   "Combo8"
      Top             =   600
      Width           =   3975
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   2400
      TabIndex        =   1
      ToolTipText     =   "Fecha de la factura"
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
   Begin VB.Label Label12 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Hasta fecha de entrega"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   555
      TabIndex        =   9
      Top             =   1080
      Width           =   1680
   End
   Begin VB.Label Label14 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "< ENTER = Todos >"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   3480
      TabIndex        =   3
      Top             =   360
      Width           =   1455
   End
   Begin VB.Label Label26 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   555
      TabIndex        =   2
      Top             =   600
      Width           =   480
   End
End
Attribute VB_Name = "InfEntM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Snp As Recordset
Dim Qry As QueryDef
Dim Clte As Recordset
Dim Temp As Recordset

Private Sub Imprimo()
    IM.Execute "Delete * from IMPRESION"
    Set Temp = IM.OpenRecordset("IMPRESION")
    
    Set Snp = Nothing
    xCons = "Entregas x mes"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Clte = IIf(Combo8.Tag = "", "*", Combo8.Tag)
    Qry!FE = DateText1
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveFirst
        Do Until Snp.EOF
            Temp.AddNew
            Temp(0) = Snp("Cliente")
            Temp(1) = Snp("Razon-Social")
            Temp(2) = Snp("Nro-OC")
            Temp(3) = Snp("Fec-Ent")
            Temp(4) = Snp("Numero")
            Temp(5) = Snp("Articulo")
            Temp(6) = Snp("Identificacion")
            Temp(7) = Snp("Pdte")
            Temp(8) = APunto(Snp("Imp-Unit"), gbSepDec)
            Temp(9) = APunto(Val(Snp("Imp-Unit")) * Val(Snp("Pdte")), gbSepDec)
            Temp.Update
            Snp.MoveNext
        Loop
        If Option1.Value = True Then
            Listado "InfArtPV", CrystalReport1
        Else
            Listado "InfArtP", CrystalReport1
        End If
    Else
        MsgBox "No hay entregas pendientes", 64
        Limpio
        Combo8.SetFocus
    End If
End Sub


Private Sub Limpio()
    Combo8.Clear
    Combo8.Text = ""
    Combo8.Tag = ""
    BorroFechaL DateText1
    Option1.Value = False
    Option2.Value = False
End Sub

Private Sub ValidoDatos()
    If Combo8 <> "(Todos)" Then
        Valido Me, Clte, "Razon-Social", Combo8.Text, "Codigo", Combo8
        If EncontroVal = 1 Then
            Combo8.Text = ""
            Combo8.SetFocus
            Exit Sub
        End If
    Else
        Combo8.Tag = ""
    End If
    If Not IsDate(DateText1) Then
        EncontroVal = 1
        BorroFechaL DateText1
        DateText1.SetFocus
        Exit Sub
    End If
    If Option1.Value = False And Option2.Value = False Then
        EncontroVal = 1
        Exit Sub
    End If
End Sub

Private Sub Combo8_GotFocus()
    Foco Combo8
End Sub


Private Sub Combo8_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo8 <> "" Then
            BCombo Me, Combo8, "Clientes", "Razon-Social", "CODIGO", 2, "", Clte
            If Combo8.Tag <> "" Then DateText1.SetFocus
        Else
            Combo8 = "(Todos)"
            Combo8.Tag = ""
            DateText1.SetFocus
        End If
    End If
End Sub


Private Sub Command1_Click()
    EncontroVal = 0
    ValidoDatos
    If EncontroVal = 0 Then Imprimo
End Sub

Private Sub Command2_Click()
    Limpio
    Combo8.SetFocus
End Sub

Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateText1) Then
            Option1.SetFocus
        Else
            BorroFechaL DateText1
        End If
    End If
End Sub


Private Sub Form_Load()
    Limpio
    Set Clte = DB.OpenRecordset("Clientes")
End Sub

Private Sub Option1_Click()
    Command1.SetFocus
End Sub


Private Sub Option2_Click()
    Command1.SetFocus
End Sub


