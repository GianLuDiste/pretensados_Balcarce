VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form Ajustes 
   Appearance      =   0  'Flat
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Ajustes de Cta. Cte. de Clientes"
   ClientHeight    =   3495
   ClientLeft      =   615
   ClientTop       =   1215
   ClientWidth     =   7125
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
   Icon            =   "Ajustes.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   3495
   ScaleWidth      =   7125
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Appearance      =   0  'Flat
      Caption         =   "Generar &Débito"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   510
      Left            =   2842
      TabIndex        =   5
      Top             =   2520
      Width           =   1455
   End
   Begin VB.TextBox Text2 
      Alignment       =   1  'Right Justify
      ForeColor       =   &H00008000&
      Height          =   285
      Left            =   4440
      TabIndex        =   3
      Text            =   "0.00"
      Top             =   1680
      Width           =   1215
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
      Height          =   510
      Left            =   4402
      TabIndex        =   6
      Top             =   2520
      Width           =   1440
   End
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Caption         =   "Generar &Crédito"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   510
      Left            =   1282
      TabIndex        =   4
      Top             =   2520
      Width           =   1440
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
      Left            =   1200
      MaxLength       =   15
      TabIndex        =   1
      Text            =   "Text1"
      Top             =   1200
      Width           =   5415
   End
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
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   1200
      Sorted          =   -1  'True
      TabIndex        =   0
      Text            =   "Combo1"
      Top             =   720
      Width           =   5415
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   2160
      TabIndex        =   2
      ToolTipText     =   "Fecha de la factura"
      Top             =   1680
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
   Begin VB.Label Label6 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Importe $"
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
      Left            =   3600
      TabIndex        =   10
      Top             =   1680
      Width           =   660
   End
   Begin VB.Label Label12 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha"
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
      Left            =   1560
      TabIndex        =   8
      Top             =   1680
      Width           =   450
   End
   Begin VB.Label Label9 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Detalle"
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
      Left            =   480
      TabIndex        =   9
      Top             =   1200
      Width           =   495
   End
   Begin VB.Label Label15 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente"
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
      Left            =   480
      TabIndex        =   7
      Top             =   720
      Width           =   480
   End
End
Attribute VB_Name = "Ajustes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Clte As Recordset
Dim ContDeudas As Recordset
Dim ContPagos As Recordset
Dim Cta As Recordset

Dim Permiso As String
Private Sub Alta()
    Command3D1.Enabled = True
    Command3D2.Enabled = True
    Combo1.Enabled = False
    Combo1.Text = "(nuevo)"
    '-----------------------------------------------------
    Text1.SetFocus '<<<
End Sub

Private Sub MandoND()
    'Nuevo #Deuda
    ContDeudas.MoveFirst
    ProxDeu = ContDeudas("Ultimo") + 1
    ContDeudas.Edit
    ContDeudas("Ultimo") = ProxDeu
    ContDeudas.Update
    
    'Nuevo #Pago
    ContPagos.MoveFirst
    ProxPag = ContPagos("Ultimo") + 1
    ContPagos.Edit
    ContPagos("Ultimo") = ProxPag
    ContPagos.Update
    
    '-------------------------------------------
    Cta.AddNew
    Cta("Nro-Deuda") = ProxDeu
    Cta("Cliente") = Combo1.Tag
    Cta("Nro-Pago") = ProxPag
    Cta("Referencia") = Trim(Text1)
    Cta("Fecha") = DateText1
    Cta("Creditos") = 0
    Cta("Importe") = CDbl(Text2)
    Cta("Saldo") = 0
    Cta("Doc") = "RE"    'AJ
    Cta.Update
    'Grabo importe neto del Recibo
    Cta.AddNew
    Cta("Nro-Deuda") = ProxDeu
    Cta("Cliente") = Combo1.Tag
    Cta("Nro-Pago") = ProxPag
    Cta("Referencia") = Trim(Text1)
    Cta("Fecha") = DateText1
    Cta("Debitos") = CDbl(Text2)
    Cta("Importe") = 0
    Cta("Saldo") = 0
    Cta("Doc") = "AJ"   'RE
    Cta.Update

    '-------------------------------------------
    MsgBox "Nº Interno: " & ProxDeu, 64
End Sub

Private Sub Combo1_GotFocus()
    Foco Combo1
End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo1, "Clientes", "Razon-Social", "Codigo", 2, "", Clte
        If Combo1.Tag <> "" Then
            Text1.SetFocus
        End If
    End If
End Sub








Private Sub Command1_Click()
    If InStr(Permiso, "A") = 0 Then
        MsgBox "No tiene autorización para dar de Alta", vbCritical
        Exit Sub
    End If
    
    res = MsgBox("¿Confirma el débito por $ " & Text2 & " ?", 36)
    If res = 6 Then
        EncontroVal = 0
        ValidoDatos
        If EncontroVal = 0 Then
            MandoND
            Command3D2_Click
        End If
    End If
End Sub

Private Sub Command3D1_Click()
    If InStr(Permiso, "A") = 0 Then
        MsgBox "No tiene autorización para dar de Alta", vbCritical
        Exit Sub
    End If
    
    res = MsgBox("¿Confirma el crédito por $ " & Text2 & " ?", 36)
    If res = 6 Then
        EncontroVal = 0
        ValidoDatos
        If EncontroVal = 0 Then
            MandoNC
            Command3D2_Click
        End If
    End If
End Sub

Private Sub Command3D2_Click()
    Limpio
    Combo1.SetFocus
End Sub

Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateText1) Then
            Text2.SetFocus
        Else
            BorroFechaL DateText1
        End If
    End If
End Sub


Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Consultar", vbCritical
        Unload Me
    End If
End Sub

Private Sub Form_Load()
    Set ContDeudas = DB.OpenRecordset("CONTADOR FACTURAS")
    Set ContPagos = DB.OpenRecordset("CONTADOR MOV")
    Set Clte = DB.OpenRecordset("CLIENTES")
    Set Cta = DB.OpenRecordset("CTA CTE")
    Limpio
    
    Permiso = qPermisos(ByVal gbNivel, "FAC13")
End Sub

Private Sub Limpio()
    Combo1.Clear: Combo1.Text = "": Combo1.Tag = ""
    Text1.Text = ""
    DateText1 = Format(Date, "dd/mm/yyyy")
    Text2 = ""
    Command3D1.Enabled = True
End Sub

Private Sub MandoNC()
    'Nuevo #Deuda
    ContDeudas.MoveFirst
    ProxDeu = ContDeudas("Ultimo") + 1
    ContDeudas.Edit
    ContDeudas("Ultimo") = ProxDeu
    ContDeudas.Update
    
    'Nuevo #Pago
    ContPagos.MoveFirst
    ProxPag = ContPagos("Ultimo") + 1
    ContPagos.Edit
    ContPagos("Ultimo") = ProxPag
    ContPagos.Update
    
    '-------------------------------------------
    Cta.AddNew
    Cta("Nro-Deuda") = ProxDeu
    Cta("Cliente") = Combo1.Tag
    Cta("Nro-Pago") = ProxPag
    Cta("Referencia") = Trim(Text1)
    Cta("Fecha") = DateText1
    Cta("Creditos") = 0
    Cta("Importe") = CDbl(Text2) * (-1)  'Es neg?
    Cta("Saldo") = 0
    Cta("Doc") = "RE"    'AJ
    Cta.Update
    'Grabo importe neto del Recibo
    Cta.AddNew
    Cta("Nro-Deuda") = ProxDeu
    Cta("Cliente") = Combo1.Tag
    Cta("Nro-Pago") = ProxPag
    Cta("Referencia") = Trim(Text1)
    Cta("Fecha") = DateText1
    Cta("Creditos") = CDbl(Text2)
    Cta("Importe") = 0
    Cta("Saldo") = 0
    Cta("Doc") = "AJ"   'RE
    Cta.Update

    '-------------------------------------------
    
    'Movimientos?
    
    '-------------------------------------------
    MsgBox "Nº Interno: " & ProxDeu, 64
End Sub
Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text1 <> "" Then DateText1.SetFocus
    End If
End Sub

Private Sub ValidoDatos()
    Valido Me, Clte, "Razon-Social", Combo1.Text, "Codigo", Combo1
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
    If IsNumeric(Text2) Then
        If CDbl(Text2) = 0 Then
            EncontroVal = 1
            Text2.SetFocus
            Exit Sub
        End If
    Else
        EncontroVal = 1
        Text2 = ""
        Text2.SetFocus
        Exit Sub
    End If
End Sub

Private Sub Verifico()

End Sub





Private Sub Text2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text2) Then
            Text2.Text = ADecimal(gbSepDec, Text2.Text)
            If CDbl(Text2) > 0 Then
                Text2 = Format(Text2, "Fixed")
                Command3D1.SetFocus
            End If
        Else
            Text2 = ""
        End If
    End If
End Sub










