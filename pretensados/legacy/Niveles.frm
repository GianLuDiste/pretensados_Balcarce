VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#4.6#0"; "CRYSTL32.OCX"
Begin VB.Form Niveles 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6165
   ClientLeft      =   1200
   ClientTop       =   780
   ClientWidth     =   9660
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
   Icon            =   "Niveles.frx":0000
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6165
   ScaleWidth      =   9660
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   8400
      Top             =   240
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   262150
   End
   Begin VB.CommandButton Command1 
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
      Height          =   735
      Left            =   8160
      Picture         =   "Niveles.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   16
      ToolTipText     =   "Listado de Niveles"
      Top             =   3600
      Width           =   1215
   End
   Begin VB.CommandButton AgrBut 
      Appearance      =   0  'Flat
      Caption         =   "&Agregar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   8160
      TabIndex        =   0
      Top             =   720
      Width           =   1215
   End
   Begin VB.CommandButton BorBut 
      Appearance      =   0  'Flat
      Caption         =   "&Borrar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   8160
      TabIndex        =   2
      Top             =   1920
      Width           =   1215
   End
   Begin VB.CommandButton ModBut 
      Appearance      =   0  'Flat
      Caption         =   "&Modificar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   8160
      TabIndex        =   1
      Top             =   1320
      Width           =   1215
   End
   Begin MSDBGrid.DBGrid DBGrid1 
      Height          =   4095
      Left            =   240
      OleObjectBlob   =   "Niveles.frx":074C
      TabIndex        =   14
      Top             =   240
      Width           =   7695
   End
   Begin VB.Frame Panel2 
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
      Left            =   8160
      TabIndex        =   10
      Top             =   2520
      Width           =   1215
      Begin VB.TextBox Text2 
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
         Height          =   285
         Left            =   480
         TabIndex        =   3
         Text            =   "0"
         Top             =   360
         Width           =   450
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "#"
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
         Left            =   240
         TabIndex        =   15
         Top             =   360
         Width           =   135
      End
   End
   Begin VB.Frame Panel1 
      Height          =   1575
      Left            =   240
      TabIndex        =   11
      Top             =   4320
      Width           =   9135
      Begin VB.ComboBox Combo1 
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
         Height          =   315
         Left            =   4200
         Sorted          =   -1  'True
         TabIndex        =   5
         Text            =   "Combo1"
         Top             =   480
         Width           =   3615
      End
      Begin VB.TextBox Text4 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         IMEMode         =   3  'DISABLE
         Left            =   4200
         MaxLength       =   50
         PasswordChar    =   "*"
         TabIndex        =   7
         Text            =   "Text3"
         Top             =   1080
         Width           =   3615
      End
      Begin VB.TextBox Text3 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         IMEMode         =   3  'DISABLE
         Left            =   240
         MaxLength       =   50
         PasswordChar    =   "*"
         TabIndex        =   6
         Text            =   "Text3"
         Top             =   1080
         Width           =   3855
      End
      Begin VB.TextBox Text1 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   240
         MaxLength       =   50
         TabIndex        =   4
         Text            =   "Text1"
         Top             =   480
         Width           =   3855
      End
      Begin VB.TextBox IntText1 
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
         Height          =   255
         Left            =   3480
         TabIndex        =   13
         Text            =   "0"
         Top             =   360
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.CommandButton Command3D1 
         Appearance      =   0  'Flat
         Caption         =   "&Grabar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   7920
         TabIndex        =   8
         Top             =   360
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
         Height          =   495
         Left            =   7920
         TabIndex        =   9
         Top             =   840
         Width           =   975
      End
      Begin VB.Label Label5 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nivel"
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
         Left            =   4200
         TabIndex        =   19
         Top             =   240
         Width           =   360
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Confirmar contraseña"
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
         Left            =   4200
         TabIndex        =   18
         Top             =   840
         Width           =   1500
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Contraseña"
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
         Left            =   240
         TabIndex        =   17
         Top             =   840
         Width           =   825
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nombre"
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
         Left            =   240
         TabIndex        =   12
         Top             =   240
         Width           =   585
      End
   End
End
Attribute VB_Name = "Niveles"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Tabla As String
Dim qAlta As String
Dim qModi As String
Dim qBorr As String
Dim qCons As String
'-------------------
Dim TabNv As Recordset
Dim Qry As QueryDef
Dim Snp As Recordset
Dim qTab As QueryDef
Dim op As String





Private Sub Apago()
    Text1 = ""
    Text3 = ""
    Text4 = ""
    Combo1.Text = "": Combo1.Tag = ""
    IntText1 = -1
    Text1.Enabled = False
    Text3.Enabled = False
    Text4.Enabled = False
    Combo1.Enabled = False
    Command3D1.Enabled = False
End Sub

Private Sub Combo1_GotFocus()
    Call Foco(Combo1)
End Sub


Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo1 <> "" Then
            Call BCombo(Me, Combo1, "Niveles", "DESCRIPCION", "CODIGO", 2, "", TabNv) '<<<
            If Combo1.Tag <> "" Then Text3.SetFocus
        End If
    End If
End Sub


Private Sub Command1_Click()
    Call Listado("Niveles", CrystalReport1)
End Sub

Private Sub Command3D1_Click()
    EncontroVal = 0
    Call ValidoDatos
    If EncontroVal = 0 Then
        Call Grabo
        Call Limpio
        AgrBut.SetFocus
    End If
End Sub

Private Sub Command3D2_Click()
    Call Limpio
    AgrBut.SetFocus
End Sub

Private Sub AgrBut_Click()
    Panel2.Visible = False
    op = "A"
    IntText1 = -1
    Text1.Enabled = True
    Text3.Enabled = True
    Text4.Enabled = True
    Combo1.Enabled = True
    Text1.SetFocus
End Sub

Private Sub BorBut_Click()
    op = "B"
    Panel2.Visible = True
    Text2.Enabled = True
    Text2.SetFocus
End Sub

Private Sub Form_Activate()
    AgrBut.SetFocus
End Sub

Private Sub ModBut_Click()
    op = "M"
    Panel2.Visible = True
    Text2.Enabled = True
    Text2.SetFocus
End Sub


Private Sub DBGrid1_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    Call LeoDatos(ByVal RowBuf, StartLocation, ByVal ReadPriorRows)
End Sub



Private Sub Form_Load()
    Me.Caption = "Niveles"
    Call CentraForm(Me)
    Tabla = "Niveles"
    qAlta = "Niveles_A"
    qModi = "Niveles_M"
    qBorr = "Niveles_B"
    qCons = "Niveles_C"
    Set TabNv = DB.OpenRecordset("Niveles")
    Call Limpio
    Call Lleno(TabNv, Combo1, "Descripcion")
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Erase Matriz
End Sub

Private Sub LlenoGrid()
    Erase Matriz
    mFils = -1
    mCols = 5

    Set Qry = DB.QueryDefs(qCons)
    Qry!Co = "*"
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)

    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils = Snp.RecordCount
        ReDim Matriz(mCols, mFils)
        For i = 0 To mFils - 1
            Matriz(0, i) = i + 1
            Matriz(1, i) = Snp("Niveles.Descripcion")
            Matriz(2, i) = Snp("Codigo")
            Matriz(3, i) = Snp("Niveles.Descripcion")
            Matriz(4, i) = Snp("Nivel")
            If i <> mFils - 1 Then Snp.MoveNext
        Next i
        BorBut.Enabled = True
        ModBut.Enabled = True
    End If
    DBGrid1.Refresh
End Sub

Private Sub Grabo()
    If op = "A" Then
        Set qTab = DB.QueryDefs(qAlta)
        qTab!De = Text1
        qTab!Psw = Text3
        qTab!Nvl = Combo1.Tag
        qTab.Execute
    Else
        Set qTab = DB.QueryDefs(qModi)
        qTab!Co = IntText1
        qTab!De = Text1
        qTab!Psw = Text3
        qTab!Nvl = Combo1.Tag
        qTab.Execute
    End If
    Set qTab = Nothing
End Sub

Private Sub Limpio()
    Fila = -1
    op = ""
    Text2.Text = ""
    Panel2.Visible = False
    
    AgrBut.Enabled = True
    BorBut.Enabled = False
    ModBut.Enabled = False
    Call Apago
    
    Erase Matriz
    mCols = 5
    mFils = -1
    Call LlenoGrid
    DBGrid1.Refresh
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text1.Text = UCase$(Text1)
        If Text1.Text <> "" Then
            OK = "S"
            For i = 0 To mFils - 1
                If Trim(Text1) = Trim(Matriz(1, i)) Then
                    If IntText1 <> Matriz(2, i) Then
                        OK = "N"
                    End If
                End If
            Next i
            If OK = "S" Then
                Combo1.SetFocus
            Else
                MsgBox "Ya existe!", vbExclamation
            End If
        End If
    End If
End Sub



Private Sub ValidoDatos()
    If Text1.Text = "" Then
        EncontroVal = 1
        Text1.SetFocus
        Exit Sub
    End If
    'Me fijo si está repetido
    For i = 0 To mFils - 1
        If Trim(Text1) = Trim(Matriz(1, i)) Then
            If IntText1 <> Matriz(2, i) Then
                EncontroVal = 1
                MsgBox "Ya existe!", 16
                Text1.SetFocus
                Exit Sub
            End If
        End If
    Next i
    
    Call Valido(Me, TabNv, "Descripcion", Combo1.Text, "Codigo", Combo1)
    If EncontroVal = 1 Then
        Combo1.Text = ""
        Combo1.Tag = ""
        Combo1.SetFocus
        Exit Sub
    End If

    If Text3 = "" Then
        EncontroVal = 1
        Text3.SetFocus
        Exit Sub
    End If
    If Text4 = "" Then
        EncontroVal = 1
        Text4.SetFocus
        Exit Sub
    Else
        If Text3 <> Text4 Then
            EncontroVal = 1
            MsgBox "Contraseña incorrecta!", 16
            Text4 = ""
            Text4.SetFocus
            Exit Sub
        End If
    End If
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Not IsNumeric(Text2) Then Exit Sub
        X = Val(Text2)       'X = #
        fff = -1
        For k = 0 To mFils - 1
            If Val(Matriz(0, k)) = X Then
                fff = k
                Exit For
            End If
        Next k
        If fff >= 0 Then
            C = 0
            Text1 = Matriz(1, fff)
            IntText1 = Matriz(2, fff)
            
            If op = "B" Then
                r = MsgBox("¿Confirma el borrado de " & Trim(Matriz(1, fff)) & "?", 36)
                If r = 6 Then
                    DB.Execute "Delete * from SUBNiveles where SUBNiveles.CODIGO = " & IntText1
                    DB.Execute "Delete * from PROVNiveles where PROVNiveles.RUBRO = " & IntText1
                
                    Set qTab = DB.QueryDefs(qBorr)
                    qTab!Co = IntText1
                    qTab.Execute
                    Set qTab = Nothing
                End If
                Call Limpio
                AgrBut.SetFocus
            Else
                Text1.Enabled = True
                Text3.Enabled = True
                Text4.Enabled = True
                Text1.SetFocus
            End If
        Else
            Text2 = ""
        End If
    End If
End Sub


Private Sub Text3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text3.Text = UCase$(Text3.Text)
        If Text3.Text <> "" Then Text4.SetFocus
    End If
End Sub


Private Sub Text4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text4.Text = UCase$(Text4.Text)
        If Text4.Text <> "" Then
            If Text4.Text = Text3.Text Then
                Command3D1.Enabled = True
                Command3D1.SetFocus
            Else
                MsgBox "Contraseña incorrecta", 16
                Text4.Text = ""
            End If
        End If
    End If
End Sub


