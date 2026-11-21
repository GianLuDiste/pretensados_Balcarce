VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form ImpYaR 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Impresión de Remitos"
   ClientHeight    =   2025
   ClientLeft      =   885
   ClientTop       =   2640
   ClientWidth     =   5400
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
   Icon            =   "ImpYaR.frx":0000
   LinkTopic       =   "Form2"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2025
   ScaleWidth      =   5400
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command3D2 
      Appearance      =   0  'Flat
      Caption         =   "&Imp. ahora"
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
      Left            =   4200
      Picture         =   "ImpYaR.frx":058A
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   120
      Width           =   1095
   End
   Begin VB.Frame Panel3D3 
      Height          =   1935
      Left            =   120
      TabIndex        =   4
      Top             =   0
      Width           =   3975
      Begin VB.TextBox Text1 
         Alignment       =   2  'Center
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
         Height          =   255
         Left            =   2040
         TabIndex        =   1
         Text            =   "0"
         Top             =   1080
         Width           =   375
      End
      Begin VB.TextBox IntText2 
         Alignment       =   2  'Center
         ForeColor       =   &H00000080&
         Height          =   255
         Left            =   2040
         TabIndex        =   0
         Text            =   "0"
         Top             =   720
         Width           =   1095
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Copias :"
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
         Left            =   1320
         TabIndex        =   6
         Top             =   1080
         Width           =   570
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Nro. a Imprimir :"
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
         Left            =   795
         TabIndex        =   5
         Top             =   720
         Width           =   1095
      End
   End
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Caption         =   "Imp. &luego"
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
      Left            =   4200
      Picture         =   "ImpYaR.frx":0F8C
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1080
      Width           =   1095
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   0
      Top             =   0
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
   End
End
Attribute VB_Name = "ImpYaR"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Remi As Recordset
Dim ContR As Recordset
Dim Impre As Recordset
Dim Qry As QueryDef
Dim Snp As Recordset

Private Sub Command3D1_Click()
    Unload Me
End Sub

Private Sub Command3D2_Click()
    EncontroVal = 0
    ValidoDatos
    If EncontroVal = 0 Then Imprimir
    Unload Me
End Sub

Private Sub Form_Activate()
    IntText2.SetFocus
End Sub

Private Sub Form_Load()
    Set Remi = DB.OpenRecordset("REMITOS")
        Remi.Index = "Nro-Int"
    Set ContR = DB.OpenRecordset("CONTADOR REM IMP")
    Set Impre = IM.OpenRecordset("IMPRESION")
    Limpiar
    UltRem
End Sub

Private Sub Imprimir()
    Command3D2.Enabled = False
    IM.Execute "Delete * from IMPRESION"
    
    Set Qry = DB.QueryDefs("Impresion Remito")
    Qry!NR = gDeuda
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Remi.Index = "Nro-Int"
        Remi.Seek "=", gDeuda
        If Not Remi.NoMatch Then
            Remi.Edit
            Remi("Numero") = IntText2
            Remi.Update
            '----------
            Snp.MoveFirst
            Do Until Snp.EOF
                Impre.AddNew
                Impre(0) = Snp("D")
                Impre(1) = Snp("M")
                Impre(2) = Snp("A")
                Impre(3) = Snp("Clientes.Razon-Social")
                Impre(4) = Snp("Clientes.Direccion")
                Impre(5) = Trim(Snp("Ciudades.Descripcion")) & " (" & Trim(Snp("Clientes.Cod-Postal")) & ")"
                Impre(6) = Snp("Clientes.Cuit")
                Impre(7) = Snp("Cantidad")
                Impre(8) = Snp("Identificacion")
                Impre(9) = Snp("Bultos")
                Impre(10) = APunto(Snp("Imp-Total"), gbSepDec)
                Impre(11) = Snp("Nro-Rem")
                Impre(12) = IntText2
                'Datos Transporte
                Impre(13) = Snp("Transportistas.Razon-Social")
                Impre(14) = Snp("Chofer")
                Impre(15) = Trim(Snp("Transportistas.Direccion")) & " (" & Snp("Transportistas.Cod-Postal") & ") " & Snp("Ciudades_1.Descripcion")
                Impre(16) = Snp("Transportistas.CUIT")
                Impre(17) = Snp("Patente")
                Impre(18) = Snp("Patente_Acoplado")
                  
                
                Impre.Update
                Snp.MoveNext
            Loop
            '--------------
            ContR.MoveFirst
            ContR.Edit
            ContR("Ultimo") = Val(IntText2)
            ContR.Update
            '--------------
            For cop = 1 To Val(Text1)
                ListadoI "Remito", CrystalReport1
            Next cop
        End If
    End If
End Sub

Private Sub IntText2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        ContR.MoveFirst
        Num = ContR("Ultimo")
        
        If Val(IntText2) <= Num Then
            MsgBox "Nro. de Comprobante ya impreso. Traigo próximo y verifique", 16
            UltRem
            IntText2.SetFocus
            Exit Sub
        Else
            If Val(IntText2) > Val(Num) + 1 Then
                r = MsgBox("Nro. de Comprobante no consecutivo !!! ¿Confirma?", 36)
                If r <> 6 Then
                    IntText2.SetFocus
                    Exit Sub
                Else
                    IntText2 = Format(IntText2, "00000000")
                    Text1.SetFocus
                End If
            Else
                IntText2 = Format(IntText2, "00000000")
                Text1.SetFocus
            End If
        End If
    End If
End Sub

Private Sub Limpiar()
    IntText2.Text = 0
    Text1 = ""
    Command3D2.Enabled = True
End Sub

Private Sub UltRem()
    ContR.MoveFirst
    IntText2 = ContR("Ultimo") + 1
    IntText2 = Format(IntText2, "00000000")
End Sub

Private Sub ValidoDatos()
    'Miro correlatividad
    ContR.MoveFirst
    Num = ContR("Ultimo")
    
    If Val(IntText2) <= Val(Num) Then
        EncontroVal = 1
        MsgBox "Nro. de Comprobante ya impreso. Traigo próximo y verifique", 16
        UltRem
        IntText2.SetFocus
        Exit Sub
    Else
        If Val(IntText2) > Val(Num) + 1 Then
            r = MsgBox("Nro. de Comprobante no consecutivo !!! ¿Confirma?", 36)
            If r <> 6 Then
                EncontroVal = 1
                IntText2.SetFocus
                Exit Sub
            End If
        End If
    End If
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text1) Then
            If Val(Text1) > 0 Then
                Command3D2.SetFocus
            Else
                Text1 = ""
            End If
        Else
            Text1 = ""
        End If
    End If
End Sub


