VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form CancDocP 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cancelación de Documentos Pendientes (Proveedores)"
   ClientHeight    =   5700
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8040
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5700
   ScaleWidth      =   8040
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command3D2 
      Appearance      =   0  'Flat
      Caption         =   "&Cancelar"
      Height          =   510
      Left            =   6480
      TabIndex        =   8
      Top             =   4320
      Width           =   1320
   End
   Begin VB.CommandButton Command1 
      Appearance      =   0  'Flat
      Caption         =   "Generar &Crédito"
      Height          =   510
      Left            =   6480
      TabIndex        =   7
      Top             =   3720
      Width           =   1335
   End
   Begin VB.TextBox Text4 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   7080
      TabIndex        =   6
      Text            =   "0"
      Top             =   2520
      Width           =   495
   End
   Begin VB.CommandButton AgrBut 
      Appearance      =   0  'Flat
      Caption         =   "Agregar"
      Height          =   495
      Left            =   6480
      TabIndex        =   4
      Top             =   1440
      Width           =   1335
   End
   Begin VB.CommandButton BorBut 
      Appearance      =   0  'Flat
      Caption         =   "Quitar"
      Height          =   495
      Left            =   6480
      TabIndex        =   5
      Top             =   1920
      Width           =   1335
   End
   Begin VB.TextBox FloatText2 
      Alignment       =   1  'Right Justify
      ForeColor       =   &H00008000&
      Height          =   285
      Left            =   6480
      Locked          =   -1  'True
      TabIndex        =   15
      TabStop         =   0   'False
      Text            =   "0.00"
      Top             =   3240
      Width           =   1290
   End
   Begin VB.TextBox Text2 
      Alignment       =   1  'Right Justify
      ForeColor       =   &H000000FF&
      Height          =   285
      Left            =   6480
      Locked          =   -1  'True
      TabIndex        =   13
      TabStop         =   0   'False
      Text            =   "0.00"
      Top             =   960
      Width           =   1290
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Left            =   240
      MaxLength       =   15
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   5160
      Width           =   4695
   End
   Begin VB.ComboBox Combo1 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   240
      Sorted          =   -1  'True
      TabIndex        =   0
      Text            =   "Combo1"
      Top             =   480
      Width           =   5895
   End
   Begin MSDBGrid.DBGrid DBGrid1 
      Height          =   3615
      Left            =   240
      OleObjectBlob   =   "CancDocP.frx":0000
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   1200
      Width           =   5925
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   5040
      TabIndex        =   3
      ToolTipText     =   "Fecha de la factura"
      Top             =   5160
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
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "#"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   6840
      TabIndex        =   17
      Top             =   2520
      Width           =   105
   End
   Begin VB.Label Label26 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Total Cancelado $"
      ForeColor       =   &H00008000&
      Height          =   195
      Left            =   6480
      TabIndex        =   16
      Top             =   3000
      Width           =   1305
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Total Pdte. $"
      ForeColor       =   &H000000FF&
      Height          =   195
      Left            =   6675
      TabIndex        =   14
      Top             =   720
      Width           =   915
   End
   Begin VB.Label Label9 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Detalle"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   240
      TabIndex        =   12
      Top             =   4920
      Width           =   495
   End
   Begin VB.Label Label12 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   5040
      TabIndex        =   11
      Top             =   4920
      Width           =   450
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Proveedor"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   240
      TabIndex        =   10
      Top             =   240
      Width           =   735
   End
   Begin VB.Label Label29 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "COMPROBANTES PENDIENTES"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   240
      TabIndex        =   9
      Top             =   960
      Width           =   5925
   End
End
Attribute VB_Name = "CancDocP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim op As String
Dim ContPagos As Recordset
Dim Prov As Recordset
Dim Cta As Recordset

Dim Permiso As String
Private Sub Calculo()
    tc = 0
    For i = 0 To mFils1 - 1
        If Matriz1(6, i) = 1 Then
            tc = tc + CDbl(Matriz1(5, i))
        End If
    Next i
    FloatText2 = Format(tc, "Fixed")
End Sub

Private Sub Limpio()
    op = ""
    mFils1 = -1
    mCols1 = 7
    Erase Matriz1
    DBGrid1.Refresh
    Combo1.Clear: Combo1.Tag = "": Combo1.Text = ""
    Text1.Text = ""
    DateText1 = Format(Date, "dd/mm/yyyy")
    Text2 = "0.00"
    FloatText2 = "0.00"
    Text4 = ""
    Text4.Enabled = False
End Sub

Private Sub TraigoPdtes()
    Text2 = 0
    mFils1 = -1
    mCols1 = 6
    Erase Matriz1
    xCons = "Comprobantes Pdtes Prv"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Prov = Combo1.Tag
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)

    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils1 = Snp.RecordCount
        ReDim Matriz1(mCols1, mFils1)
        For F = 0 To mFils1 - 1
            Matriz1(0, F) = F + 1
            Matriz1(1, F) = Snp("Nro-Deuda")
            Matriz1(2, F) = Snp("Doc")
            Matriz1(3, F) = Snp("Letra") & " " & Format(Snp("Sucursal"), "0000") & "-" & Format(Snp("Nro-Fac"), "00000000")
            Matriz1(4, F) = Snp("Fecha")
            Matriz1(5, F) = Format(Snp("Saldo"), "Fixed")
            Matriz1(6, F) = 0
            Text2 = CDbl(Text2) + CDbl(Snp("Saldo"))
            If F <> mFils1 - 1 Then Snp.MoveNext
        Next F
    End If
    Text2 = Format(Text2, "Fixed")
    DBGrid1.Refresh
End Sub

Private Sub AgrBut_Click()
    op = "A"
    Text4.Enabled = True
    Text4.SetFocus
End Sub

Private Sub BorBut_Click()
    op = "B"
    Text4.Enabled = True
    Text4.SetFocus
End Sub


Private Sub Combo1_GotFocus()
    Foco Combo1
End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo1, "Proveedores", "Razon-Social", "Codigo", 2, "", Prov
        If Combo1.Tag <> "" Then
            TraigoPdtes
            AgrBut.Enabled = True
            BorBut.Enabled = True
            If mFils1 > 0 Then
                AgrBut.SetFocus
            Else
                Command3D2.SetFocus
            End If
        End If
    End If
End Sub

Private Sub Command1_Click()
    If InStr(Permiso, "M") = 0 Then
        MsgBox "No tiene autorización para Modificar", vbCritical
        Exit Sub
    End If
    
    If CDbl(FloatText2) > 0 Then
        res = MsgBox("¿Confirma el crédito por $ " & FloatText2 & " ?", 36)
        If res = 6 Then
            EncontroVal = 0
            ValidoDatos
            If EncontroVal = 0 Then
                MandoNC
                Command3D2_Click
            End If
        End If
    End If
End Sub

Private Sub Command3D2_Click()
    Limpio
    Combo1.SetFocus
End Sub

Private Sub DBGrid1_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    LeoDatosM ByVal RowBuf, StartLocation, ByVal ReadPriorRows, Matriz1, ByVal mFils1
End Sub


Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Consultar", vbCritical
        Unload Me
    End If
End Sub

Private Sub Form_Load()
    Set ContPagos = DB.OpenRecordset("CONTADOR MOV")
    Set Prov = DB.OpenRecordset("PROVEEDORES")
    Set Cta = DB.OpenRecordset("CTA CTE PRV")
    Limpio
    
    Permiso = qPermisos(ByVal gbNivel, "PRV08")
End Sub

Private Sub ValidoDatos()
    Valido Me, Prov, "Razon-Social", Combo1.Text, "Codigo", Combo1
    If EncontroVal = 1 Then
        Combo1.Text = ""
        Combo1.SetFocus
        Exit Sub
    End If
    If Text1.Text = "" Then
        EncontroVal = 1
        Text1.SetFocus
        Exit Sub
    End If
    If Not IsDate(DateText1) Then
        EncontroVal = 1
        BorroFechaL DateText1
        DateText1.SetFocus
        Exit Sub
    End If
End Sub


Private Sub MandoNC()
    'Nuevo #Pago
    ContPagos.MoveFirst
    ProxPag = ContPagos("Ultimo") + 1
    ContPagos.Edit
    ContPagos("Ultimo") = ProxPag
    ContPagos.Update
    
    'Cta. Cte. <<< -----------------------------
    For k = 0 To mFils1 - 1
        If Val(Matriz1(6, k)) > 0 Then
            Deu = Trim(Matriz1(1, k))
            Docu = Trim(Matriz1(2, k))
            Cta.Index = "Deuda+Doc"
            Cta.Seek "=", Deu, Docu
            If Not Cta.NoMatch Then
                'Actualizo saldo
                Cta.Edit
                Cta("Saldo") = 0
                Cta.Update
                'Registro pago
                Cta.AddNew
                Cta("Nro-Deuda") = Matriz1(1, k)
                Cta("Proveedor") = Combo1.Tag
                Cta("Nro-Pago") = ProxPag
'                Cta("Referencia") = Trim(Text1)
                Cta("Fecha") = DateText1
                Cta("Creditos") = 0
                Cta("Importe") = CDbl(Matriz1(5, k)) * (-1)
                Cta("Saldo") = 0
                Cta("Doc") = "RE"   'AJ
                Cta.Update
            End If
        End If
    Next k
    
    'Grabo importe neto del Recibo
    Cta.AddNew
    Cta("Proveedor") = Combo1.Tag
    Cta("Nro-Pago") = ProxPag
'    Cta("Referencia") = Trim(Text1)
    Cta("Fecha") = DateText1
    Cta("Debitos") = CDbl(FloatText2)
    Cta("Importe") = 0
    Cta("Saldo") = 0
    Cta("Doc") = "AJ"   'RE
    Cta.Update
    
    MsgBox "Movimiento Nº: " & ProxPag, 64
End Sub

Private Sub Text4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text4) Then
            If Val(Text4) = 0 Then
                Text4 = ""
                Exit Sub
            End If
            'Busco renglón (resto 1 porque numeré las filas a partir de 1, no de 0
            X = Val(Text4) - 1
            If X > mFils1 - 1 Then
                Text4 = ""
                Exit Sub
            End If
            'Si agrega
            If op = "A" Then
                Matriz1(6, X) = 1
            Else
                'Si borra
                Matriz1(6, X) = 0
            End If
            DBGrid1.Refresh
            Text4 = ""
            Text4.Enabled = False
            Calculo
            If AgrBut.Enabled = True Then
                AgrBut.SetFocus
            Else
                Command3D2.SetFocus
            End If
        Else
            Text4 = ""
        End If
    End If
End Sub


