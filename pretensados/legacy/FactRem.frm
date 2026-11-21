VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "comctl32.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form FactRem 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Facturas a Clientes - Edición del Nro. de Remito"
   ClientHeight    =   7515
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9345
   Icon            =   "FactRem.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7515
   ScaleWidth      =   9345
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame5 
      Caption         =   "[ Remitos ]"
      Height          =   3495
      Left            =   2640
      TabIndex        =   41
      Top             =   3840
      Visible         =   0   'False
      Width           =   4215
      Begin VB.CommandButton Command7 
         Appearance      =   0  'Flat
         Caption         =   "Grabar"
         Height          =   495
         Left            =   360
         Picture         =   "FactRem.frx":23D2
         Style           =   1  'Graphical
         TabIndex        =   51
         Top             =   1680
         Width           =   975
      End
      Begin VB.TextBox Text7 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   720
         MaxLength       =   50
         TabIndex        =   49
         Text            =   "Text7"
         Top             =   3000
         Width           =   465
      End
      Begin VB.TextBox Text6 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2400
         MaxLength       =   50
         TabIndex        =   45
         Text            =   "Text6"
         Top             =   3000
         Width           =   1425
      End
      Begin VB.CommandButton Command6 
         Appearance      =   0  'Flat
         Caption         =   "Cerrar"
         Height          =   495
         Left            =   360
         Picture         =   "FactRem.frx":24F5
         Style           =   1  'Graphical
         TabIndex        =   44
         Top             =   2280
         Width           =   975
      End
      Begin VB.CommandButton Command4 
         Appearance      =   0  'Flat
         Caption         =   "Borrar"
         Height          =   495
         Left            =   360
         Picture         =   "FactRem.frx":2603
         Style           =   1  'Graphical
         TabIndex        =   43
         Top             =   1080
         Width           =   975
      End
      Begin VB.CommandButton Command3 
         Appearance      =   0  'Flat
         Caption         =   "Agregar"
         Height          =   495
         Left            =   360
         Picture         =   "FactRem.frx":2714
         Style           =   1  'Graphical
         TabIndex        =   42
         Top             =   480
         Width           =   975
      End
      Begin ComctlLib.ListView ListView1 
         Height          =   2295
         Left            =   1440
         TabIndex        =   48
         Top             =   480
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   4048
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         _Version        =   327682
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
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
         NumItems        =   0
      End
      Begin VB.Label Label8 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "#"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   480
         TabIndex        =   50
         Top             =   3000
         Width           =   105
      End
      Begin VB.Label Label6 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nro. Remito"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   1440
         TabIndex        =   46
         Top             =   3000
         Width           =   840
      End
   End
   Begin VB.TextBox Text13 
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
      Left            =   4920
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   24
      Text            =   "0.00"
      Top             =   5760
      Width           =   825
   End
   Begin VB.TextBox Text15 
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
      Left            =   5760
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   28
      Text            =   "0.00"
      Top             =   6000
      Width           =   1545
   End
   Begin VB.TextBox Text14 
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
      Left            =   5760
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   26
      Text            =   "0.00"
      Top             =   5760
      Width           =   1545
   End
   Begin VB.TextBox Text5 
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
      Left            =   5760
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   22
      Text            =   "0.00"
      Top             =   5520
      Width           =   1545
   End
   Begin VB.TextBox Text4 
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
      Left            =   4920
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   21
      Text            =   "0.00"
      Top             =   5520
      Width           =   825
   End
   Begin VB.Frame Frame3 
      Height          =   660
      Left            =   1560
      TabIndex        =   37
      Top             =   5280
      Width           =   1215
      Begin VB.TextBox Text3 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   480
         MaxLength       =   50
         TabIndex        =   39
         Text            =   "Text3"
         Top             =   240
         Width           =   465
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "#"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   240
         TabIndex        =   38
         Top             =   240
         Width           =   105
      End
   End
   Begin VB.Frame Frame1 
      Height          =   2175
      Index           =   0
      Left            =   240
      TabIndex        =   29
      Top             =   120
      Width           =   7215
      Begin VB.TextBox Text2 
         Height          =   285
         Left            =   240
         Locked          =   -1  'True
         TabIndex        =   7
         Text            =   "Text2"
         ToolTipText     =   "Nro. impreso de la factura"
         Top             =   1680
         Width           =   6735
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
         Left            =   4920
         Locked          =   -1  'True
         TabIndex        =   3
         Text            =   "Text1"
         ToolTipText     =   "Número Interno"
         Top             =   360
         Width           =   450
      End
      Begin VB.ComboBox Combo3 
         Appearance      =   0  'Flat
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   5400
         Locked          =   -1  'True
         Sorted          =   -1  'True
         TabIndex        =   4
         Text            =   "Combo3"
         Top             =   360
         Width           =   735
      End
      Begin VB.ComboBox Combo2 
         Appearance      =   0  'Flat
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   4920
         Locked          =   -1  'True
         Sorted          =   -1  'True
         TabIndex        =   5
         Text            =   "Combo2"
         Top             =   720
         Width           =   1215
      End
      Begin VB.TextBox Text12 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   4920
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   6
         Text            =   "Text12"
         ToolTipText     =   "Nro. impreso de la factura"
         Top             =   1080
         Width           =   1215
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
         Left            =   1800
         TabIndex        =   0
         Text            =   "0"
         ToolTipText     =   "Número Interno"
         Top             =   360
         Width           =   1095
      End
      Begin MSMask.MaskEdBox DateText1 
         Height          =   300
         Left            =   1800
         TabIndex        =   1
         ToolTipText     =   "Fecha de la factura"
         Top             =   720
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
      Begin MSMask.MaskEdBox DateText2 
         Height          =   300
         Left            =   1800
         TabIndex        =   2
         ToolTipText     =   "Fecha de vencimiento"
         Top             =   1080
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
      Begin VB.Label Label19 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Número"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   4080
         TabIndex        =   36
         Top             =   1080
         Width           =   555
      End
      Begin VB.Label Label21 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Sucursal"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   4080
         TabIndex        =   35
         Top             =   720
         Width           =   615
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   4080
         TabIndex        =   34
         Top             =   360
         Width           =   315
      End
      Begin VB.Label Label7 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   240
         TabIndex        =   33
         Top             =   1440
         Width           =   480
      End
      Begin VB.Label Label3 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fec.Vto."
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   1080
         TabIndex        =   32
         Top             =   1080
         Width           =   600
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   1080
         TabIndex        =   31
         Top             =   720
         Width           =   450
      End
      Begin VB.Label Label28 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nro. Int.:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   960
         TabIndex        =   30
         Top             =   360
         Width           =   780
      End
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
      Left            =   5760
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   20
      Text            =   "0.00"
      Top             =   5280
      Width           =   1545
   End
   Begin VB.Frame Frame2 
      Height          =   975
      Left            =   240
      TabIndex        =   16
      Top             =   6360
      Width           =   8895
      Begin VB.CommandButton Command1 
         Appearance      =   0  'Flat
         Caption         =   "&Vs. remitos"
         Height          =   495
         Left            =   7680
         Picture         =   "FactRem.frx":2888
         Style           =   1  'Graphical
         TabIndex        =   47
         Top             =   305
         Width           =   975
      End
      Begin VB.TextBox Text9 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   6480
         MaxLength       =   50
         TabIndex        =   14
         Text            =   "0"
         Top             =   480
         Width           =   1035
      End
      Begin VB.TextBox Text10 
         Height          =   285
         Left            =   240
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   13
         Text            =   "Text10"
         Top             =   480
         Width           =   6105
      End
      Begin VB.Label Label16 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nro. Remito"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   6600
         TabIndex        =   18
         Top             =   240
         Width           =   840
      End
      Begin VB.Label Label13 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Artículo"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   240
         TabIndex        =   17
         Top             =   240
         Width           =   555
      End
   End
   Begin VB.CommandButton Command2 
      Appearance      =   0  'Flat
      Caption         =   "&Editar ítem"
      Height          =   495
      Left            =   240
      Picture         =   "FactRem.frx":2A15
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   5400
      Width           =   1215
   End
   Begin VB.Frame Frame4 
      Height          =   2175
      Left            =   7560
      TabIndex        =   15
      Top             =   120
      Width           =   1575
      Begin VB.CommandButton Command5 
         Appearance      =   0  'Flat
         Caption         =   "Buscar"
         Height          =   495
         Left            =   360
         Picture         =   "FactRem.frx":2B39
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Buscar"
         Top             =   1440
         Width           =   930
      End
      Begin VB.CommandButton Command3D1 
         Appearance      =   0  'Flat
         Caption         =   "&Grabar"
         Height          =   495
         Left            =   360
         Picture         =   "FactRem.frx":2C56
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "Guarda los cambios efectuados"
         Top             =   240
         Width           =   930
      End
      Begin VB.CommandButton Command3D2 
         Appearance      =   0  'Flat
         Cancel          =   -1  'True
         Caption         =   "&Cancelar"
         Height          =   495
         Left            =   360
         Picture         =   "FactRem.frx":2D69
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Cancela las modificaciones"
         Top             =   840
         Width           =   930
      End
   End
   Begin MSDBGrid.DBGrid DBGrid1 
      Height          =   2655
      Left            =   240
      OleObjectBlob   =   "FactRem.frx":2E77
      TabIndex        =   11
      Top             =   2520
      Width           =   8895
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Percep. IIBB"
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
      Height          =   255
      Left            =   3600
      TabIndex        =   40
      Top             =   5520
      Width           =   1215
   End
   Begin VB.Label Label18 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Sub Total $"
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
      Height          =   255
      Left            =   3600
      TabIndex        =   27
      Top             =   5280
      Width           =   1215
   End
   Begin VB.Label Label20 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "% IVA"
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
      Height          =   255
      Left            =   3600
      TabIndex        =   25
      Top             =   5760
      Width           =   1215
   End
   Begin VB.Label Label22 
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
      Height          =   255
      Left            =   3600
      TabIndex        =   23
      Top             =   6000
      Width           =   1215
   End
   Begin VB.Label Label17 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "xxxxxxxxxx"
      ForeColor       =   &H000000C0&
      Height          =   195
      Left            =   360
      TabIndex        =   19
      Top             =   6120
      Width           =   720
   End
End
Attribute VB_Name = "FactRem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Clte As Recordset
Dim Factura As Recordset
Dim ItFac As Recordset
Dim Remito As Recordset
Dim RemIt As Recordset
Dim FacR As Recordset
Dim Sucur As Recordset
Dim MatRem()
Dim filRem As Long
Dim MatRemO()
Dim filRemO As Long


Dim Permiso As String
Private Sub Grabo()
    'Ítems <<< ------------------------------------------
    ItFac.Index = "Id"
    For i = 0 To mFils - 1
        ItFac.Seek "=", Matriz(8, i)
        If Not ItFac.NoMatch Then
            ItFac.Edit
            ItFac("Nro-Rem") = Val(Matriz(5, i))
            ItFac.Update
        End If
    Next i
    'Marco los remitos como facturados <<< --------------
    Remito.Index = "Nro-Int"
    For r = 0 To filRem - 1
        Remito.Seek "=", MatRem(r)
        If Not Remito.NoMatch Then
            Remito.Edit
            Remito("Estado") = "F"
            Remito.Update
        End If
    Next r
  
    '------------------- <Fin> ---------------------------
    Command3D2_Click
End Sub

Private Sub Limpio()
    Text1 = ""
    Erase MatRem
    filRem = -1
    IntText1.Locked = False: IntText1.Text = 0
    Text12 = ""
    Text2 = ""
    Combo2.Text = ""
    Combo2.Tag = ""
    Combo3.Text = ""
    Combo3.Tag = ""
    Frame5.Visible = False
    Command1.Enabled = False
    BorroFechaL DateText1
    BorroFechaL DateText2
    '-------------------------------
    Command3D1.Enabled = False
    Command3D2.Enabled = False
    Command5.Enabled = True
    '-------------------------------
    Text7 = ""
    Text8 = "0.00"
    Text4 = "0.00"
    Text5 = "0.00"
    Text9 = ""
    Text10 = ""
    Text13 = "0.00"
    Text14 = "0.00"
    Text15 = "0.00"
    Label17.Caption = ""
    
    Text9.Enabled = False
    Text10.Enabled = False
    
    Command2.Enabled = False
    mFils = -1
    mCols = 9
    Erase Matriz
    DBGrid1.Enabled = False
    DBGrid1.Refresh
    Frame1(0).Visible = True
    Frame3.Visible = False: Text3 = ""
End Sub



Private Sub TraigoDatos()
    Command3D1.Enabled = True
    Command3D2.Enabled = True
    Command2.Enabled = True
    Command5.Enabled = False
    '-------------------------------------------------------
    'Campos <<<
    IntText1 = Factura("Nro-Int")
    Text1 = Factura("Doc")
    Traigo Me, Clte, "Codigo", Factura("Cliente"), "Razon-Social", Text2
    If IsDate(Factura("Fecha")) Then DateText1 = Format(Factura("Fecha"), "dd/mm/yyyy")
    If IsDate(Factura("Fecha-Vto")) Then DateText2 = Format(Factura("Fecha-Vto"), "dd/mm/yyyy")
    If Factura("Importe-Total") <> "" Then Text8 = Format(Factura("Importe-Total"), "Fixed")
    If Factura("Porc-Iva") <> "" Then Text13 = Format(Factura("Porc-Iva"), "Fixed")
    If Factura("Importe-Iva") <> "" Then Text14 = Format(Factura("Importe-Iva"), "Fixed")
    If Factura("Porc-IIBB") <> "" Then Text4 = Format(Factura("Porc-IIBB"), "Fixed")
    If Factura("Importe-IIBB") <> "" Then Text5 = Format(Factura("Importe-IIBB"), "Fixed")
    If Factura("Importe-Neto") <> "" Then Text15 = Format(Factura("Importe-Neto"), "Fixed")
    If Factura("Letra") <> "" Then
        Combo3.Text = Factura("Letra")
        Combo3.Tag = Factura("Letra")
    End If
    If Factura("Sucursal") <> "" Then
        Traigo Me, Sucur, "Codigo", Factura("Sucursal"), "Descripcion", Combo2
        Combo2.Text = Format(Combo2.Text, "0000")
    End If
    Combo2.Locked = True
    Combo3.Locked = True
    If Text1 <> "FA" Then Command3D1.Enabled = False
End Sub

Private Sub ValidoDatos()
    If mFils <= 0 Then
        EncontroVal = 1
        MsgBox "No hay remitos seleccionados", vbExclamation
        Exit Sub
    End If
    If Combo3.Text <> "A" And Combo3.Text <> "B" And Combo3.Text <> "X" Then
        EncontroVal = 1
        Combo3.Text = ""
        Combo3.SetFocus
        Exit Sub
    End If
    Valido Me, Sucur, "Descripcion", Combo2.Text, "Codigo", Combo2
    If EncontroVal = 1 Then
        Combo2.Text = ""
        Combo2.Tag = ""
        Combo2.SetFocus
        Exit Sub
    End If
    If Not IsDate(DateText1) Then
        BorroFechaL DateText1
        EncontroVal = 1
        DateText1.SetFocus
        Exit Sub
    End If
    If Not IsDate(DateText2) Then
        BorroFechaL DateText2
        EncontroVal = 1
        DateText2.SetFocus
        Exit Sub
    Else
        If DateValue(DateText2) < DateValue(DateText1) Then
            EncontroVal = 1
            BorroFechaL DateText2
            DateText2.SetFocus
            Exit Sub
        End If
    End If
End Sub










Private Sub Command1_Click()
    FillList
    Text7 = ""
    Frame5.Visible = True
End Sub
Private Sub FillList()
   'Vacío la lista
   For t = ListView1.ListItems.Count To 1 Step -1
    ListView1.ListItems.Remove (t)
   Next t
    Text6 = ""

   ' Declaro una variable para agregar objetos ListItem.
   Dim itmX As ListItem

   ' Mientras el registro no sea el último, agrego un objeto ListItem.
   ' Utilizo el campo Nro. Rem. para el texto del objeto ListItem y
   ' el campo Nro. Item para el SubItem(1)

    X = Val(Text3) - 1

    Set rstItRem = DB.OpenRecordset("Select FACTURAS_REM.[NRO-INT], FACTURAS_REM.[NRO-ITEM], " _
            & "FACTURAS_REM.[NRO-REM], REMITOS.NUMERO " _
            & "From FACTURAS_REM LEFT JOIN REMITOS ON FACTURAS_REM.[NRO-REM] = REMITOS.[NRO-INT] " _
            & "where FACTURAS_REM.[Nro-Int] = " & IntText1.Text _
            & " and [Nro-Item] = " & Matriz(8, X))
   If rstItRem.RecordCount > 0 Then
        rstItRem.MoveFirst
        While Not rstItRem.EOF
            Set itmX = ListView1.ListItems.Add(, , rstItRem![Nro-Rem])
            If Not IsNull(rstItRem![Nro-Item]) Then itmX.SubItems(1) = CStr(rstItRem![Numero])
            If Not IsNull(rstItRem![Nro-Item]) Then itmX.SubItems(2) = CStr(rstItRem![Nro-Item])
            rstItRem.MoveNext
        Wend
    End If
    ListView1.Refresh
End Sub


Private Sub Command2_Click()
    Text3 = ""
    Frame3.Visible = True
    Text3.SetFocus
End Sub

Private Sub Command3_Click()
    Text6 = ""
    Text6.Enabled = True: Text6.SetFocus
End Sub

Private Sub Command3D1_Click()
    If InStr(Permiso, "M") = 0 Then
        MsgBox "No tiene autorización para Modificar", vbCritical
        Exit Sub
    End If
    
    r = MsgBox("¿Confirma la operación?", vbYesNo)
    If r = 6 Then
        EncontroVal = 0
        ValidoDatos
        If EncontroVal = 0 Then Grabo
    End If
End Sub


Private Sub Command3D2_Click()
    Limpio
    IntText1.SetFocus
End Sub

Private Sub Command4_Click()
    Text7.SetFocus
End Sub

Private Sub Command5_Click()
    gOC = 0
    BusqxNro.Text1 = "FA"
    BusqxNro.Show 1
    If gOC > 0 Then
        IntText1 = gOC
        IntText1_KeyPress (13)
    End If
End Sub

Private Sub Command6_Click()
    Frame5.Visible = False
End Sub

Private Sub Command7_Click()
    r = MsgBox("¿Confirma los números de remito?", vbYesNo)
    If r = 6 Then
        X = Val(Text3) - 1
        If X >= 0 Then
            If ListView1.ListItems.Count > 0 Then
                DB.Execute "Delete from FACTURAS_REM " _
                    & "where FACTURAS_REM.[Nro-Int] = " & IntText1.Text & " and [Nro-Item] = " & Matriz(8, X)
                End If
        
                For t = 1 To ListView1.ListItems.Count
                    FacR.AddNew
                    FacR("Nro-Int") = IntText1.Text
                    FacR("Nro-Item") = ListView1.ListItems(t).SubItems(2)
                    FacR("Nro-Rem") = ListView1.ListItems(t).Text
                    FacR.Update
                    
                    'Marco el rem. como facturado
                    Remito.Index = "Nro-Int"
                    Remito.Seek "=", ListView1.ListItems(t).Text
                    If Not Remito.NoMatch Then
                        Remito.Edit
                        Remito("Estado") = "F"
                        Remito.Update
                    End If
                Next t
        End If
    End If
End Sub


Private Sub DateText1_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub


Private Sub DateText2_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub


Private Sub DBGrid1_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    LeoDatos ByVal RowBuf, StartLocation, ByVal ReadPriorRows
End Sub


Private Sub DBGrid1_UnboundWriteData(ByVal RowBuf As MSDBGrid.RowBuffer, WriteLocation As Variant)
    EscriboDatos ByVal RowBuf, WriteLocation
End Sub

Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Consultar", vbCritical
        Unload Me
    End If
End Sub

Private Sub Form_Load()
    Set Clte = DB.OpenRecordset("Clientes")
    Set Artic = DB.OpenRecordset("Articulos")
    Set Factura = DB.OpenRecordset("Facturas")
    Set ItFac = DB.OpenRecordset("Facturas Items")
    Set Remito = DB.OpenRecordset("Remitos")
    Set RemIt = DB.OpenRecordset("Remitos Items")
    Set FacR = DB.OpenRecordset("Facturas_Rem")
    Set Sucur = DB.OpenRecordset("Sucursales")
    
    ' Agrego los objetos ColumnHeaders
    ListView1.ColumnHeaders.Add , , "IdRem", 0, lvwColumnLeft
    ListView1.ColumnHeaders.Add , , "Nro.Remito", 1400
    ListView1.ColumnHeaders.Add , , "Item", 0
    ' Asigno a la propiedad View el valor Report.
    ListView1.View = lvwReport
    
    Limpio
    Combo3.AddItem "A": Combo3.AddItem "B": Combo3.AddItem "X"
    Lleno Sucur, Combo2, "Descripcion"
    
    Permiso = qPermisos(ByVal gbNivel, "FAC04")
End Sub


Sub LlenoGrid()
    Screen.MousePointer = 11
    mCols = 9
    mFils = -1
    Erase Matriz
    Erase MatRem
    filRem = 0
    Set Snp = Nothing
    xCons = "Items de Factura"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Nro = IntText1
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        '---------------
        'Matriz de remitos
        filRem = 1
        ReDim MatRem(filRem)
        MatRem(filRem - 1) = Snp("Nro-Rem")
        RemAnt = Snp("Nro-Rem")
        '---------------
        mFils = Snp.RecordCount
        ReDim Matriz(mCols, mFils)
        For i = 0 To mFils - 1
            '-----------
            If Snp("Nro-Rem") <> RemAnt And Snp("Nro-Rem") > 0 Then
                filRem = filRem + 1
                ReDim Preserve MatRem(filRem)
                MatRem(filRem - 1) = Snp("Nro-Rem")
                RemAnt = Snp("Nro-Rem")
            End If
            '-----------
            If Snp("Articulo") <> 0 Then
                Matriz(0, i) = Snp("Identificacion")
                Matriz(1, i) = Snp("Articulo")
            Else
                If Snp("Material") <> 0 Then
                    Matriz(0, i) = Snp("Descripcion")
                    Matriz(1, i) = Snp("Material")
                Else
                    Matriz(0, i) = Snp("Detalle")
                End If
            End If
            
            Matriz(2, i) = Snp("Cantidad")
            Matriz(3, i) = Format(Snp("Importe-Neto"), "Fixed")
            Matriz(4, i) = Format(Snp("Tot"), "Fixed")
            
            If Snp("Nro-Rem") <> 0 Then
                Matriz(5, i) = Snp("Nro-Rem")
                Matriz(6, i) = Snp("Remitos.Numero")
            Else
                If Snp("IdRem_Obra") <> 0 Then
                    Matriz(5, i) = Snp("IdRem_Obra")
                    Matriz(6, i) = Snp("Remitos_Obras.Numero")
                End If
            End If
            
            Matriz(7, i) = i + 1
            Matriz(8, i) = Snp("Id")
            If i < mFils - 1 Then Snp.MoveNext
        Next i
    End If
    DBGrid1.Enabled = True
    DBGrid1.Refresh
    Screen.MousePointer = 0
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Erase Matriz
    Erase MatRem
End Sub


Private Sub IntText1_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub IntText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(IntText1) Then
            Factura.Index = "Nro-Int"
            Factura.Seek "=", IntText1
            If Factura.NoMatch Then
                MsgBox "La factura no existe", vbCritical
                Limpio
                IntText1.SetFocus
            Else
                IntText1.Locked = True
                TraigoDatos
                LlenoGrid
                Command3D2.SetFocus
            End If
        Else
            IntText1 = 0
        End If
    End If
End Sub







Private Sub ListView1_ItemClick(ByVal Item As ComctlLib.ListItem)
    xIt = Item.Index
 '   Text1 = Item.Text
 '   Text2 = Item.SubItems(2)
End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Not IsNumeric(Text3) Then
            Text3 = ""
        Else
            If Val(Text3) <= 0 Then
                Text3 = ""
            Else
                X = Val(Text3) - 1
                If X >= mFils Then
                    Text3 = ""
                Else
                    If IsNull(Matriz(6, X)) Then GoTo Bajo
                    If Val(Matriz(6, X)) > 0 Then
                        r = MsgBox("El ítem ya tiene Remito asignado. ¿Continúa?", vbYesNo)
                        If r = 6 Then
                            GoTo Bajo
                        Else
                            Text3 = ""
                        End If
                    Else
Bajo:
                        Command1.Enabled = True 'Vs. Rem.
                        Text10.Enabled = True
                        Text9.Enabled = True
                        Text10.Text = Matriz(0, X)
                        Text10.Tag = Matriz(1, X)
                        If Matriz(6, X) <> "" Then Text9.Text = Matriz(6, X)
                        If Matriz(6, X) <> "" Then Text9.Tag = Matriz(5, X)
                        Text9.SetFocus
                    End If
                End If
            End If
        End If
    End If
End Sub


Private Sub Text6_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text6 = "" Then Exit Sub
    
        If IsNumeric(Text6) Then
            If Val(Text6) > 0 Then
                '----- Chequeo que exista ------
                Remito.Index = "Numero"
                Remito.Seek "=", Text6
                If Remito.NoMatch Then
                    MsgBox "El remito no existe", vbCritical
                    Text6 = ""
                Else
                    NInt = Remito("Nro-Int")
                    '----- Chequeo que el remito tenga el artículo -----
                    RemIt.Index = "Nro+Art"
                    RemIt.Seek "=", NInt, Text10.Tag
                    If RemIt.NoMatch Then
                        r = MsgBox("El Remito no contiene el artículo. ¿Continúa?", vbYesNo)
                        If r = 6 Then
                            GoTo Subo
                        Else
                            Text6 = ""
                        End If
                    Else
Subo:
                        '----- Subo línea ------
                        X = Val(Text3) - 1
                        Dim itmX As ListItem
                        Set itmX = ListView1.ListItems.Add(, , NInt)
                        If Not IsNull(Text6.Text) Then itmX.SubItems(1) = CStr(Text6.Text)
                        If Not IsNull(Matriz(8, X)) Then itmX.SubItems(2) = Matriz(8, X)
                        '------------------------
                        Text6 = ""
                        ListView1.Refresh
                        
                        
                        
                        'NO LO AGREGO XQ LO GRABO AL TOQUE
        '                If NInt > 0 Then
                            'Agrego el Remito a la matriz
        '                    If filRem < 0 Then filRem = 0
         '                   filRem = filRem + 1
          '                  ReDim Preserve MatRem(filRem)
           '                 MatRem(filRem - 1) = NInt
            '            End If
                        
                        If Command2.Enabled = True Then Command2.SetFocus
                    End If
                End If
            End If
        Else
            Text6 = ""
        End If
    End If

End Sub


Private Sub Text7_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        t = Val(Text7.Text)
    
        If t <= 0 Or t > ListView1.ListItems.Count Then Exit Sub
    

            ListView1.ListItems.Remove (t)

    End If
End Sub


Private Sub Text9_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub Text9_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text9 = "" Then
            NInt = 0
            GoTo Subo
        End If
    
        If IsNumeric(Text9) Then
            If Val(Text9) > 0 Then
                '----- Chequeo que exista ------
                Remito.Index = "Numero"
                Remito.Seek "=", Text9
                If Remito.NoMatch Then
                    MsgBox "El remito no existe", vbCritical
                    Text9 = ""
                Else
                    NInt = Remito("Nro-Int")
                    '----- Chequeo que el remito tenga el artículo -----
                    RemIt.Index = "Nro+Art"
                    RemIt.Seek "=", NInt, Text10.Tag
                    If RemIt.NoMatch Then
                        r = MsgBox("El Remito no contiene el artículo. ¿Continúa?", vbYesNo)
                        If r = 6 Then
                            GoTo Subo
                        Else
                            Text9 = ""
                        End If
                    Else
Subo:
                        '----- Subo línea ------
                        X = Val(Text3) - 1
                        Matriz(6, X) = Val(Text9)
                        Matriz(5, X) = NInt
                        '------------------------
                        Text10 = "": Text10.Enabled = False
                        Text9 = "": Text9.Enabled = False
                        Text3 = ""
                        Frame3.Visible = False
                        DBGrid1.Refresh
                        
                        If NInt > 0 Then
                            'Agrego el Remito a la matriz
                            If filRem < 0 Then filRem = 0
                            filRem = filRem + 1
                            ReDim Preserve MatRem(filRem)
                            MatRem(filRem - 1) = NInt
                        End If
                        
                        If Command2.Enabled = True Then Command2.SetFocus
                    End If
                End If
            End If
        Else
            Text9 = ""
        End If
    End If
End Sub


