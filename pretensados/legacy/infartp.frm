VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form InfArtP 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Informe de Entregas Pendientes"
   ClientHeight    =   2925
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5700
   HelpContextID   =   310
   Icon            =   "infartp.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2925
   ScaleWidth      =   5700
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Appearance      =   0  'Flat
      Caption         =   "&Imprimir"
      Height          =   615
      Left            =   1710
      Picture         =   "infartp.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   2040
      Width           =   1095
   End
   Begin VB.CommandButton Command2 
      Appearance      =   0  'Flat
      Caption         =   "&Cancelar"
      Height          =   615
      Left            =   2895
      Picture         =   "infartp.frx":0E44
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   2040
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   615
      Left            =   120
      TabIndex        =   3
      Top             =   1200
      Width           =   5295
      Begin VB.OptionButton Option2 
         Caption         =   "&Sin Valorizar"
         Height          =   255
         Left            =   3000
         TabIndex        =   5
         Top             =   240
         Width           =   1335
      End
      Begin VB.OptionButton Option1 
         Caption         =   "&Valorizado"
         Height          =   255
         Left            =   1320
         TabIndex        =   4
         Top             =   240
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
      Top             =   480
      Width           =   3975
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
   Begin VB.Label Label14 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "< ENTER = Todos >"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   2160
      TabIndex        =   2
      Top             =   840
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
      TabIndex        =   1
      Top             =   480
      Width           =   480
   End
End
Attribute VB_Name = "InfArtP"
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
    xCons = "Articulos Pdtes de Entrega"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Nro = "*"
    Qry!Clte = IIf(Combo8.Tag = "", "*", Combo8.Tag)
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveFirst
        Do Until Snp.EOF
            Temp.AddNew
            Temp(0) = Snp("Cliente")
            Temp(1) = Snp("Razon-Social")
            Temp(2) = Snp("Nro-OC")
            Temp(3) = Snp("Fecha")
            Temp(4) = Snp("Numero")
            Temp(5) = Snp("Articulo")
            Temp(6) = Snp("Identificacion")
            Temp(7) = APunto(Snp("Pdte"), gbSepDec)
            Temp(8) = APunto(Snp("Imp-Unit"), gbSepDec)
            Temp(9) = APunto(CDbl(Snp("Imp-Unit")) * CDbl(Snp("Pdte")), gbSepDec)
            Temp(10) = Snp("Fec-Ent")
            Peso = IIf(Snp("Peso_Base") <> "", Snp("Peso_Base"), 0)
            Temp(11) = APunto(Peso, gbSepDec)
            Temp(12) = APunto(Peso * CDbl(Snp("Pdte")), gbSepDec)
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
            If Combo8.Tag <> "" Then Command1.SetFocus
        Else
            Combo8 = "(Todos)"
            Combo8.Tag = ""
            Option1.SetFocus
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


