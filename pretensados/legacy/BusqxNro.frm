VERSION 5.00
Begin VB.Form BusqxNro 
   Caption         =   "Búsqueda de documentos"
   ClientHeight    =   2040
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3450
   Icon            =   "BusqxNro.frx":0000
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
      Begin VB.ComboBox Combo2 
         Appearance      =   0  'Flat
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1080
         Sorted          =   -1  'True
         TabIndex        =   1
         Text            =   "Combo2"
         Top             =   600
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
Attribute VB_Name = "BusqxNro"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim tSuc As Recordset
Dim tFac As Recordset
Private Sub Busco()
    gOC = 0
    tFac.Index = "L+S+Nro"
    tFac.Seek "=", Text1, Combo3.Tag, Combo2.Tag, Text12
    If Not tFac.NoMatch Then gOC = tFac("Nro-Int")
    Unload Me
End Sub

Private Sub Limpio()
    Combo3.ListIndex = -1
    Combo2.Text = ""
    Text12.Text = ""
End Sub

Private Sub Combo2_GotFocus()
    Foco Combo2
End Sub

Private Sub Combo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo2, "Sucursales", "DESCRIPCION", "CODIGO", 2, "", tSuc
        If Combo2.Tag <> "" Then Text12.SetFocus
    End If
End Sub


Private Sub Combo3_GotFocus()
    Foco Combo3
End Sub

Private Sub Combo3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3.ListIndex >= 0 Then
            Combo3.Tag = Combo3.Text
            Combo2.SetFocus
        Else
            Combo3.Tag = ""
        End If
    End If
End Sub


Private Sub Form_Load()
    Set tSuc = DB.OpenRecordset("Sucursales")
    Set tFac = DB.OpenRecordset("Facturas")
    Combo3.AddItem "A": Combo3.AddItem "B": Combo3.AddItem "X"
    Lleno tSuc, Combo2, "Descripcion"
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


