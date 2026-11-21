VERSION 5.00
Begin VB.Form BusqxNroP 
   Caption         =   "Búsqueda de documentos"
   ClientHeight    =   2040
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3450
   Icon            =   "BusqxNroP.frx":0000
   LinkTopic       =   "Form2"
   ScaleHeight     =   2040
   ScaleWidth      =   3450
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame5 
      Height          =   1455
      Left            =   480
      TabIndex        =   4
      Top             =   240
      Width           =   2535
      Begin VB.TextBox Text2 
         Height          =   285
         Left            =   1080
         MaxLength       =   4
         TabIndex        =   1
         Text            =   "Text2"
         ToolTipText     =   "Nro. impreso de la factura"
         Top             =   600
         Width           =   1215
      End
      Begin VB.TextBox Text1 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   315
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   3
         Text            =   "Text1"
         ToolTipText     =   "Número Interno"
         Top             =   240
         Width           =   450
      End
      Begin VB.TextBox Text12 
         Height          =   285
         Left            =   1080
         MaxLength       =   8
         TabIndex        =   2
         Text            =   "Text12"
         ToolTipText     =   "Nro. impreso de la factura"
         Top             =   960
         Width           =   1215
      End
      Begin VB.ComboBox Combo3 
         Appearance      =   0  'Flat
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1560
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   240
         Width           =   735
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   240
         TabIndex        =   7
         Top             =   240
         Width           =   315
      End
      Begin VB.Label Label21 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Sucursal"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   240
         TabIndex        =   6
         Top             =   600
         Width           =   615
      End
      Begin VB.Label Label19 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Número"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   240
         TabIndex        =   5
         Top             =   960
         Width           =   555
      End
   End
End
Attribute VB_Name = "BusqxNroP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim tFac As Recordset
Private Sub Busco()
    gOC = 0
    tFac.Index = "L+S+Nro"
    tFac.Seek "=", Text1, Combo3.Tag, Text2, Text12
    If Not tFac.NoMatch Then gOC = tFac("Nro-Int")
    Unload Me
End Sub

Private Sub Limpio()
    Combo3.ListIndex = -1
    Text2.Text = ""
    Text12.Text = ""
End Sub

Private Sub Combo3_GotFocus()
    Foco Combo3
End Sub

Private Sub Combo3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3.ListIndex >= 0 Then
            Combo3.Tag = Combo3.Text
            Text2.SetFocus
        Else
            Combo3.Tag = ""
        End If
    End If
End Sub


Private Sub Form_Load()
    Set tFac = DB.OpenRecordset("Facturas Prv")
    Combo3.AddItem "A": Combo3.AddItem "B": Combo3.AddItem "C"
    Limpio
End Sub


Private Sub Text12_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text12) Then
            Text12 = Format(Text12, "00000000")
            Busco
        Else
            Text12 = ""
        End If
    End If
End Sub


Private Sub Text2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text2) Then
            Text2 = Format(Text2, "0000")
            Text12.SetFocus
        Else
            Text2 = ""
        End If
    End If
End Sub


