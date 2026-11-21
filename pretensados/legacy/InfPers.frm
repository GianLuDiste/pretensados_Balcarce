VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form InfPers 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Informe de Personal"
   ClientHeight    =   2295
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3615
   HelpContextID   =   310
   Icon            =   "InfPers.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2295
   ScaleWidth      =   3615
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Appearance      =   0  'Flat
      Caption         =   "&Imprimir"
      Height          =   735
      Left            =   2280
      Picture         =   "InfPers.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   360
      Width           =   975
   End
   Begin VB.CommandButton Command2 
      Appearance      =   0  'Flat
      Caption         =   "&Cancelar"
      Height          =   735
      Left            =   2280
      Picture         =   "InfPers.frx":0E44
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1200
      Width           =   975
   End
   Begin VB.Frame Frame1 
      Height          =   1695
      Left            =   360
      TabIndex        =   0
      Top             =   240
      Width           =   1815
      Begin VB.OptionButton Option3 
         Caption         =   "&Todos"
         Height          =   255
         Left            =   480
         TabIndex        =   5
         Top             =   1080
         Width           =   1215
      End
      Begin VB.OptionButton Option2 
         Caption         =   "&Baja"
         Height          =   255
         Left            =   480
         TabIndex        =   2
         Top             =   720
         Width           =   1215
      End
      Begin VB.OptionButton Option1 
         Caption         =   "&Activos"
         Height          =   255
         Left            =   480
         TabIndex        =   1
         Top             =   360
         Width           =   1215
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
Attribute VB_Name = "InfPers"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Impre As Recordset
Dim Snp As Recordset
Dim Qry As QueryDef

Dim Permiso As String
Private Sub Limpio()
    Option1.Value = False
    Option2.Value = False
    Option3.Value = False
End Sub

Private Sub ValidoDatos()
    If Option1.Value = False And Option2.Value = False And Option3.Value = False Then
        EncontroVal = 1
        Exit Sub
    End If
End Sub




Private Sub Command1_Click()
    If InStr(Permiso, "I") = 0 Then
        MsgBox "No tiene autorización para Imprimir", vbCritical
        Exit Sub
    End If
    
    EncontroVal = 0
    ValidoDatos
    If EncontroVal = 0 Then
        IM.Execute "Delete * from IMPRESION"
        Set Impre = IM.OpenRecordset("Impresion")
        Set Snp = Nothing
        Set Qry = DB.QueryDefs("Informe Empleados")
        If Option1.Value = True Then Qry!B = "N"
        If Option2.Value = True Then Qry!B = "S"
        If Option3.Value = True Then Qry!B = "*"
        Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
        If Snp.RecordCount > 0 Then
            Snp.MoveFirst
            Do Until Snp.EOF
                Impre.AddNew
                If Snp("Turno") = "T1" Then Impre(0) = "1º TURNO"
                If Snp("Turno") = "T2" Then Impre(0) = "2º TURNO"
                If Snp("Turno") = "T3" Then Impre(0) = "3º TURNO"
                If Snp("Turno") = "T4" Then Impre(0) = "4º TURNO"
                If Snp("Turno") = "T5" Then Impre(0) = "5º TURNO"
                Impre(1) = Snp("Empleados.Descripcion")
                Impre(2) = Snp("Domicilio")
                Impre(3) = Snp("Telefono")
                Impre(4) = Snp("Fec-Nacim")
                Impre(5) = Trim(Snp("Tipo Documento.Descripcion")) & " " & Trim(Snp("Nro-Doc"))
                Impre(6) = Snp("Fec-Ingreso")
                Impre(7) = Snp("Cuil")
                Impre(8) = Snp("Obra Social.Descripcion")
                Impre(9) = IIf(Snp("Baja") = "S", Snp("Fec-Egreso"), "NO")
                Impre.Update
                Snp.MoveNext
            Loop
            Listado "InfPers", CrystalReport1
        Else
            MsgBox "No hay empleados en esa condición", vbCritical
        End If
    End If
End Sub

Private Sub Command2_Click()
    Limpio
End Sub


Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Consultar", vbCritical
        Unload Me
    End If
End Sub

Private Sub Form_Load()
    Limpio
    Permiso = qPermisos(ByVal gbNivel, "PER07")
End Sub

Private Sub Option1_Click()
    Command1.SetFocus
End Sub


Private Sub Option2_Click()
    Command1.SetFocus
End Sub


