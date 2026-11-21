VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form InfCltes 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Listado de Clientes"
   ClientHeight    =   3015
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5700
   HelpContextID   =   310
   Icon            =   "InfCltes.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3015
   ScaleWidth      =   5700
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Appearance      =   0  'Flat
      Caption         =   "&Imprimir"
      Height          =   735
      Left            =   1680
      Picture         =   "InfCltes.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   2040
      Width           =   1095
   End
   Begin VB.CommandButton Command2 
      Appearance      =   0  'Flat
      Caption         =   "&Cancelar"
      Height          =   735
      Left            =   2895
      Picture         =   "InfCltes.frx":0E44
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
         Caption         =   "&Todos"
         Height          =   255
         Left            =   3240
         TabIndex        =   5
         Top             =   240
         Width           =   1695
      End
      Begin VB.OptionButton Option1 
         Caption         =   "con &Movimientos"
         Height          =   255
         Left            =   1320
         TabIndex        =   4
         Top             =   240
         Width           =   1575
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
      Caption         =   "< ENTER = Todas >"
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
      Caption         =   "Ciudad"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   555
      TabIndex        =   1
      Top             =   480
      Width           =   495
   End
End
Attribute VB_Name = "InfCltes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Snp As Recordset
Dim Qry As QueryDef
Dim Ciud As Recordset
Dim Temp As Recordset

Dim Permiso As String
Private Sub Imprimo()
    IM.Execute "Delete * from IMPRESION"
    Set Temp = IM.OpenRecordset("IMPRESION")
    
    Set Snp = Nothing
    If Option1.Value = True Then
        xCons = "Informe Cltes con mov"
        xTit = "Listado de Clientes (con movimientos)"
    Else
        xCons = "Informe Cltes"
        xTit = "Listado de Clientes (todos)"
    End If
    
    Set Qry = DB.QueryDefs(xCons)
    Qry!Ciud = IIf(Combo8.Tag = "", "*", Combo8.Tag)
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveFirst
        Do Until Snp.EOF
            Temp.AddNew
            Temp(0) = Snp("Clte")
            Temp(1) = Snp("Razon-Social")
            Temp(2) = Snp("Direccion")
            Temp(3) = Snp("Telefono")
            Temp(4) = Snp("Fax")
            Temp(5) = Snp("Cod-Postal")
            Temp(6) = Snp("Contacto")
            Temp(7) = Snp("Provincias.Descripcion")
            Temp(8) = Snp("Ciudades.Descripcion")
            Temp(9) = xTit
            Temp.Update
            Snp.MoveNext
        Loop
        Listado "InfCltes", CrystalReport1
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
        Valido Me, Ciud, "Descripcion", Combo8.Text, "Codigo", Combo8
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
            BCombo Me, Combo8, "Ciudades", "Descripcion", "CODIGO", 2, "", Ciud
            If Combo8.Tag <> "" Then Command1.SetFocus
        Else
            Combo8 = "(Todos)"
            Combo8.Tag = ""
            Option1.SetFocus
        End If
    End If
End Sub


Private Sub Command1_Click()
    If InStr(Permiso, "I") = 0 Then
        MsgBox "No tiene autorización para Imprimir", vbCritical
        Exit Sub
    End If
    
    EncontroVal = 0
    ValidoDatos
    If EncontroVal = 0 Then Imprimo
End Sub

Private Sub Command2_Click()
    Limpio
    Combo8.SetFocus
End Sub

Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Consultar", vbCritical
        Unload Me
    End If
End Sub

Private Sub Form_Load()
    Limpio
    Set Ciud = DB.OpenRecordset("Ciudades")
    
    Permiso = qPermisos(ByVal gbNivel, "FAC02")
End Sub

Private Sub Option1_Click()
    Command1.SetFocus
End Sub


Private Sub Option2_Click()
    Command1.SetFocus
End Sub


