VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form RemEdit 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Remitos - Cambio de estado"
   ClientHeight    =   3735
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5910
   Icon            =   "RemEdit.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3735
   ScaleWidth      =   5910
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   2010
      Picture         =   "RemEdit.frx":23D2
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Guardar los cambios"
      Top             =   2880
      Width           =   930
   End
   Begin VB.CommandButton Command3D2 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   2970
      Picture         =   "RemEdit.frx":2453
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Cancelar las modificaciones"
      Top             =   2880
      Width           =   930
   End
   Begin VB.TextBox Text8 
      Alignment       =   1  'Right Justify
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00004000&
      Height          =   285
      Left            =   1320
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   4
      Text            =   "0.00"
      Top             =   2040
      Width           =   1425
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Left            =   240
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   3
      Text            =   "Text2"
      ToolTipText     =   "Nro. impreso del remito"
      Top             =   1440
      Width           =   5295
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   2280
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   1
      Text            =   "0"
      ToolTipText     =   "Nro. impreso del remito"
      Top             =   600
      Width           =   1335
   End
   Begin VB.TextBox IntText1 
      Alignment       =   1  'Right Justify
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   285
      Left            =   240
      TabIndex        =   0
      Text            =   "0"
      ToolTipText     =   "Número Interno"
      Top             =   600
      Width           =   1215
   End
   Begin VB.CheckBox Check1 
      Caption         =   "No facturar"
      ForeColor       =   &H00800000&
      Height          =   255
      Left            =   4200
      TabIndex        =   5
      Top             =   2040
      Width           =   1215
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   4320
      TabIndex        =   2
      ToolTipText     =   "Fecha del remito"
      Top             =   600
      Width           =   1215
      _ExtentX        =   2143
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
   Begin VB.Label Label18 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Total $"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00004000&
      Height          =   285
      Left            =   240
      TabIndex        =   12
      Top             =   2040
      Width           =   975
   End
   Begin VB.Label Label21 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Nro. Impreso"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   2280
      TabIndex        =   11
      Top             =   360
      Width           =   900
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   4320
      TabIndex        =   10
      Top             =   360
      Width           =   450
   End
   Begin VB.Label Label10 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   240
      TabIndex        =   9
      Top             =   1200
      Width           =   480
   End
   Begin VB.Label Label28 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Nro. Interno"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   240
      TabIndex        =   8
      Top             =   360
      Width           =   840
   End
End
Attribute VB_Name = "RemEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Remito As Recordset
Dim Permiso As String
Dim Clte As Recordset
Private Sub Limpio()
    Text1 = ""
    Text2 = ""
    Text8 = ""
    IntText1 = 0
    BorroFechaL DateText1
End Sub

Private Sub TraigoDatos()
    'Campos <<<
    IntText1 = Remito("Nro-Int")
    Traigo Me, Clte, "Codigo", Remito("Cliente"), "Razon-Social", Text2
    If Remito("Numero") <> "" Then Text1.Text = Format(Remito("Numero"), "00000000")
    If IsDate(Remito("Fecha")) Then DateText1.Text = Format(Remito("Fecha"), "dd/mm/yyyy")
    If Remito("Imp-Total") <> "" Then Text8.Text = ADecimal(gbSepDec, Remito("Imp-Total"))
    If Remito("No-facturar") = "V" Then Check1.Value = 1
End Sub

Private Sub Command3D1_Click()
    If InStr(Permiso, "M") = 0 Then
        MsgBox "No tiene autorización para Modificar", vbCritical
        Exit Sub
    End If
    
    Remito.Index = "Nro-Int"    '<<<
    Remito.Seek "=", Trim(IntText1)     '<<<
    If Not Remito.NoMatch Then
        Remito.Edit '<<<
        If Check1.Value = 0 Then
            Remito("No-Facturar") = "F"
        Else
            Remito("No-facturar") = "V"
        End If
        Remito.Update  '<<<
    End If
    
    Limpio
    IntText1.SetFocus
End Sub


Private Sub Command3D2_Click()
    Limpio
    IntText1.SetFocus
End Sub

Private Sub DateText1_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub


Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Consultar", vbCritical
        Unload Me
    End If
End Sub

Private Sub Form_Load()
    Set Remito = DB.OpenRecordset("Remitos")
    Set Clte = DB.OpenRecordset("Clientes")
    Limpio
    Permiso = qPermisos(ByVal gbNivel, "PED02")
End Sub


Private Sub IntText1_GotFocus()
    SendKeys "{Home}+{End}"
End Sub


Private Sub IntText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(IntText1) Then
            Remito.Index = "Nro-Int"
            Remito.Seek "=", IntText1
            If Remito.NoMatch Then
                MsgBox "No existe el Remito N° " & Trim(IntText1), vbCritical
                IntText1 = 0
                Exit Sub
            Else
                TraigoDatos
                Command3D2.SetFocus
            End If
        Else
            IntText1 = 0
        End If
    End If
End Sub


Private Sub Text8_Change()

End Sub
