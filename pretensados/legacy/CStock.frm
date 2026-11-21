VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form CStock 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Control de Stock"
   ClientHeight    =   2580
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5700
   HelpContextID   =   310
   Icon            =   "CStock.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2580
   ScaleWidth      =   5700
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Appearance      =   0  'Flat
      Caption         =   "&Imprimir"
      Height          =   735
      Left            =   1710
      Picture         =   "CStock.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1560
      Width           =   1095
   End
   Begin VB.CommandButton Command2 
      Appearance      =   0  'Flat
      Caption         =   "&Cancelar"
      Height          =   735
      Left            =   2895
      Picture         =   "CStock.frx":0E44
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1560
      Width           =   1095
   End
   Begin VB.ComboBox Combo8 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1410
      Sorted          =   -1  'True
      TabIndex        =   0
      Text            =   "Combo8"
      Top             =   600
      Width           =   3735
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
      Top             =   960
      Width           =   1455
   End
   Begin VB.Label Label26 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo Artíc."
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   555
      TabIndex        =   1
      Top             =   600
      Width           =   750
   End
End
Attribute VB_Name = "CStock"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Snp As Recordset
Dim Qry As QueryDef
Dim Tipo As Recordset
Dim Temp As Recordset

Dim Permiso As String
Private Sub Imprimir()
    IM.Execute "Delete * from IMPRESION"
    Set Temp = IM.OpenRecordset("IMPRESION")
    
    Set Snp = Nothing
    xCons = "Lista Artic x Tipo"
    
    Set Qry = DB.QueryDefs(xCons)
    Qry!tip = IIf(Combo8.Tag = "", "*", Combo8.Tag)
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveFirst
        Do Until Snp.EOF
            Temp.AddNew
            Temp(0) = Snp("Tipos de Articulo.Descripcion")
            Temp(1) = Snp("Identificacion")
            Temp(2) = Snp("Articulos.Descripcion")
            Temp.Update
            Snp.MoveNext
        Loop
        Listado "CStock", CrystalReport1
    End If
End Sub


Private Sub Limpio()
    Combo8.Clear
    Combo8.Text = ""
    Combo8.Tag = ""
End Sub

Private Sub ValidoDatos()
    If Combo8 <> "(Todos)" Then
        Valido Me, Tipo, "Descripcion", Combo8.Text, "Codigo", Combo8
        If EncontroVal = 1 Then
            Combo8.Text = ""
            Combo8.SetFocus
            Exit Sub
        End If
    Else
        Combo8.Tag = ""
    End If
End Sub

Private Sub Combo8_GotFocus()
    Foco Combo8
End Sub


Private Sub Combo8_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo8 <> "" Then
            BCombo Me, Combo8, "Tipos de Articulo", "Descripcion", "CODIGO", 2, "", Tipo
            If Combo8.Tag <> "" Then Command1.SetFocus
        Else
            Combo8 = "(Todos)"
            Combo8.Tag = ""
            Command1.SetFocus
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
    If EncontroVal = 0 Then Imprimir
End Sub

Private Sub Command2_Click()
    Limpio
    Combo8.SetFocus
End Sub

Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Consultar", vbCritical
        Unload Me
    Else
        Combo8.SetFocus
    End If
End Sub

Private Sub Form_Load()
    Limpio
    Set Tipo = DB.OpenRecordset("Tipos de Articulo")
    Lleno Tipo, Combo8, "Descripcion"
    Permiso = qPermisos(ByVal gbNivel, "PRO10")
End Sub

