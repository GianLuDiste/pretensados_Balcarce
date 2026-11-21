VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "comctl32.ocx"
Begin VB.Form OCPdtes 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Artículos pendientes de entrega"
   ClientHeight    =   5115
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9225
   Icon            =   "ocpdtes.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5115
   ScaleWidth      =   9225
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox Picture2 
      BorderStyle     =   0  'None
      Height          =   1455
      Left            =   7320
      Picture         =   "ocpdtes.frx":058A
      ScaleHeight     =   1455
      ScaleWidth      =   1575
      TabIndex        =   6
      Top             =   1200
      Width           =   1575
   End
   Begin ComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   5
      Top             =   4740
      Width           =   9225
      _ExtentX        =   16272
      _ExtentY        =   661
      SimpleText      =   ""
      _Version        =   327682
      BeginProperty Panels {0713E89E-850A-101B-AFC0-4210102A8DA7} 
         NumPanels       =   1
         BeginProperty Panel1 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Object.Width           =   15699
            MinWidth        =   15699
            TextSave        =   ""
            Key             =   ""
            Object.Tag             =   ""
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Left            =   840
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   3
      Text            =   "Text1"
      Top             =   240
      Width           =   5865
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Cancelar selección"
      Height          =   735
      Left            =   7200
      Picture         =   "ocpdtes.frx":17C7
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   3840
      Width           =   1695
   End
   Begin VB.CommandButton Command3 
      Caption         =   "&Seleccionar OC"
      Height          =   735
      Left            =   7200
      Picture         =   "ocpdtes.frx":21C9
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   3000
      Width           =   1695
   End
   Begin ComctlLib.TreeView TV1 
      DragIcon        =   "ocpdtes.frx":2BCB
      Height          =   3735
      Left            =   240
      TabIndex        =   0
      Top             =   840
      Width           =   6495
      _ExtentX        =   11456
      _ExtentY        =   6588
      _Version        =   327682
      LabelEdit       =   1
      LineStyle       =   1
      Style           =   7
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label13 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente:"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   240
      TabIndex        =   4
      Top             =   240
      Width           =   525
   End
End
Attribute VB_Name = "OCPdtes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim mNode As Node       'Declaro una variable de tipo Node para crear todos los nodos
Dim Indice As Integer
Dim qItems As QueryDef
Dim sItems As Recordset
Dim YaEsta As Boolean
Private Sub LlenoArbol()
    YaEsta = True
    'Creo el primer nodo
    Set mNode = TV1.Nodes.Add()
    mNode.Text = "Entregas Pendientes"

    Set qItems = DB.QueryDefs("OC Pendientes")
    qItems!Clte = Text1.Tag
    qItems!Nro = "*"
    Set sItems = qItems.OpenRecordset()
    If sItems.RecordCount > 0 Then
        sItems.MoveFirst
        OCAnt = 0
        Do Until sItems.EOF
            If sItems("Nro-OC") <> OCAnt Then
                'Nodo Nivel 1
                Set mNode = TV1.Nodes.Add(1, tvwChild)
                mNode.Text = "OC Nº " & Format(sItems("Numero"), "000000") & "  Fecha " & sItems("Fecha")
                mNode.Tag = sItems("Nro-OC")
                OCAnt = sItems("Nro-OC")
                Indice = mNode.Index
            End If
            'Nodos Secundarios
            Set mNode = TV1.Nodes.Add(Indice, tvwChild)
            mNode.Text = BlancosIzq(Trim(sItems("Pdte")), 6) & Space(6) & sItems("Identificacion")
            mNode.Tag = sItems("Nro-OC")
            
            sItems.MoveNext
        Loop
        'Expando el nodo raíz
        TV1.Nodes(1).Expanded = True
        TV1.SetFocus
    End If
End Sub

Private Sub Command2_Click()
    gOC = 0
    Unload Me
End Sub


Private Sub Command3_Click()
    On Error GoTo Sale
    If TV1.SelectedItem.Index = 1 Then Exit Sub
    gOC = TV1.SelectedItem.Tag
    Unload Me
Sale:
    Resume Next
    Exit Sub
End Sub


Private Sub Form_Activate()
    If YaEsta = False Then LlenoArbol
End Sub

Private Sub Form_Load()
    YaEsta = False
End Sub

Private Sub TV1_NodeClick(ByVal Node As ComctlLib.Node)
    If Node.Tag <> "" Then
        StatusBar1.Panels(1).Text = "Nro. Int. de la OC: " & Node.Tag
    Else
        StatusBar1.Panels(1).Text = ""
    End If
End Sub


