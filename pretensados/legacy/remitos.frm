VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "comctl32.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form Remitos 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Remitos"
   ClientHeight    =   7035
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9345
   Icon            =   "remitos.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7035
   ScaleWidth      =   9345
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   5055
      Index           =   0
      Left            =   600
      TabIndex        =   25
      Top             =   720
      Width           =   8055
      Begin VB.TextBox Text14 
         Height          =   285
         Left            =   5280
         MaxLength       =   50
         TabIndex        =   13
         Text            =   "Text14"
         ToolTipText     =   "Nro. de patente del transporte (acoplado)"
         Top             =   4560
         Width           =   1575
      End
      Begin VB.CheckBox Check1 
         Caption         =   "No facturar"
         ForeColor       =   &H00800000&
         Height          =   255
         Left            =   6240
         TabIndex        =   52
         Top             =   360
         Width           =   1215
      End
      Begin VB.TextBox Text12 
         Height          =   285
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   12
         Text            =   "Text12"
         ToolTipText     =   "Nro. de patente del transporte"
         Top             =   4560
         Width           =   1575
      End
      Begin VB.TextBox Text11 
         Height          =   285
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   11
         Text            =   "Text11"
         Top             =   4200
         Width           =   5055
      End
      Begin VB.ComboBox Combo2 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1800
         Sorted          =   -1  'True
         TabIndex        =   10
         Text            =   "Combo2"
         Top             =   3840
         Width           =   5055
      End
      Begin VB.TextBox Text10 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   5880
         MaxLength       =   50
         TabIndex        =   9
         Text            =   "0"
         ToolTipText     =   "Nro. impreso del remito"
         Top             =   3360
         Width           =   975
      End
      Begin VB.Frame Frame3 
         Caption         =   "  Datos del Cliente  "
         Height          =   2295
         Left            =   120
         TabIndex        =   33
         Top             =   840
         Width           =   7335
         Begin VB.TextBox Text3 
            Height          =   285
            Left            =   1080
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   5
            Text            =   "Text3"
            Top             =   1680
            Width           =   2895
         End
         Begin VB.TextBox Text6 
            Height          =   285
            Left            =   4560
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   6
            Text            =   "Text6"
            Top             =   1680
            Width           =   2535
         End
         Begin VB.TextBox Text2 
            Height          =   285
            Left            =   1080
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   2
            Text            =   "Text2"
            Top             =   960
            Width           =   6015
         End
         Begin VB.TextBox Text4 
            Height          =   285
            Left            =   1080
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   3
            Text            =   "Text4"
            Top             =   1320
            Width           =   2895
         End
         Begin VB.TextBox Text5 
            Height          =   285
            Left            =   4560
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   4
            Text            =   "Text5"
            Top             =   1320
            Width           =   2535
         End
         Begin VB.ComboBox Combo1 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   1080
            Sorted          =   -1  'True
            TabIndex        =   1
            Text            =   "Combo1"
            Top             =   480
            Width           =   6015
         End
         Begin VB.Label Label10 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Social"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   240
            TabIndex        =   40
            Top             =   645
            Width           =   435
         End
         Begin VB.Label Label9 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "I.V.A."
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   240
            TabIndex        =   39
            Top             =   1680
            Width           =   390
         End
         Begin VB.Label Label11 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "CUIT"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   4080
            TabIndex        =   38
            Top             =   1680
            Width           =   375
         End
         Begin VB.Label Label8 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Dirección"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   240
            TabIndex        =   37
            Top             =   960
            Width           =   675
         End
         Begin VB.Label Label6 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Teléfono"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   240
            TabIndex        =   36
            Top             =   1320
            Width           =   630
         End
         Begin VB.Label Label5 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Fax"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   4080
            TabIndex        =   35
            Top             =   1320
            Width           =   255
         End
         Begin VB.Label Label7 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Razón"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   240
            TabIndex        =   34
            Top             =   435
            Width           =   465
         End
      End
      Begin VB.TextBox Text1 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1800
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   7
         Text            =   "0"
         ToolTipText     =   "Nro. impreso del remito"
         Top             =   3360
         Width           =   975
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
         Left            =   1200
         TabIndex        =   0
         Text            =   "0"
         ToolTipText     =   "Número Interno"
         Top             =   360
         Width           =   1215
      End
      Begin MSMask.MaskEdBox DateText1 
         Height          =   300
         Left            =   3720
         TabIndex        =   8
         ToolTipText     =   "Fecha del remito"
         Top             =   3360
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
      Begin VB.Label Label12 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nº Patente acoplado"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   3600
         TabIndex        =   62
         Top             =   4560
         Width           =   1485
      End
      Begin VB.Label Label20 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nº Patente"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   720
         TabIndex        =   50
         Top             =   4560
         Width           =   780
      End
      Begin VB.Label Label19 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Chofer"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   720
         TabIndex        =   49
         Top             =   4200
         Width           =   465
      End
      Begin VB.Label Label3 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Transportista"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   720
         TabIndex        =   48
         Top             =   3840
         Width           =   915
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Bultos"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   5280
         TabIndex        =   32
         Top             =   3360
         Width           =   435
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   3120
         TabIndex        =   31
         Top             =   3360
         Width           =   450
      End
      Begin VB.Label Label21 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nro. Impreso"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   720
         TabIndex        =   30
         Top             =   3360
         Width           =   900
      End
      Begin VB.Label Label14 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "< 0 = Nuevo >"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2520
         TabIndex        =   28
         Top             =   360
         Width           =   1020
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
         Left            =   360
         TabIndex        =   27
         Top             =   360
         Width           =   780
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "- NUEVO REMITO -"
         BeginProperty Font 
            Name            =   "Fixedsys"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   225
         Left            =   3840
         TabIndex        =   26
         Top             =   360
         Visible         =   0   'False
         Width           =   1920
      End
   End
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   5240
      Index           =   1
      Left            =   360
      TabIndex        =   41
      Top             =   600
      Width           =   8655
      Begin VB.CommandButton Command3 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   3960
         Picture         =   "remitos.frx":23D2
         Style           =   1  'Graphical
         TabIndex        =   60
         ToolTipText     =   "Eliminar ítem"
         Top             =   3360
         Width           =   735
      End
      Begin VB.CommandButton Command7 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   3240
         Picture         =   "remitos.frx":295C
         Style           =   1  'Graphical
         TabIndex        =   61
         ToolTipText     =   "Modificar ítem"
         Top             =   3360
         Width           =   735
      End
      Begin VB.CommandButton Command9 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   2400
         Picture         =   "remitos.frx":2EE6
         Style           =   1  'Graphical
         TabIndex        =   18
         ToolTipText     =   "Agregar H° elaborado"
         Top             =   3360
         Width           =   735
      End
      Begin VB.CommandButton Command8 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   1680
         Picture         =   "remitos.frx":3470
         Style           =   1  'Graphical
         TabIndex        =   17
         ToolTipText     =   "Agregar materia prima"
         Top             =   3360
         Width           =   735
      End
      Begin VB.CommandButton Command2 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   960
         Picture         =   "remitos.frx":39FA
         Style           =   1  'Graphical
         TabIndex        =   16
         ToolTipText     =   "Agregar artículo"
         Top             =   3360
         Width           =   735
      End
      Begin VB.TextBox Text13 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   5280
         TabIndex        =   19
         Text            =   "0"
         Top             =   3480
         Width           =   495
      End
      Begin MSDBGrid.DBGrid DBGrid1 
         Height          =   3015
         Left            =   120
         OleObjectBlob   =   "remitos.frx":3F84
         TabIndex        =   14
         Top             =   240
         Width           =   8415
      End
      Begin VB.CommandButton Command1 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   120
         Picture         =   "remitos.frx":5CD2
         Style           =   1  'Graphical
         TabIndex        =   15
         ToolTipText     =   "Agregar OC"
         Top             =   3360
         Width           =   735
      End
      Begin VB.Frame Frame2 
         Height          =   855
         Left            =   0
         TabIndex        =   44
         Top             =   4200
         Width           =   8535
         Begin VB.CommandButton Command6 
            Appearance      =   0  'Flat
            Height          =   495
            Left            =   7800
            Picture         =   "remitos.frx":625C
            Style           =   1  'Graphical
            TabIndex        =   53
            ToolTipText     =   "Cancelar"
            Top             =   240
            Width           =   615
         End
         Begin VB.ComboBox Combo3 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   120
            Sorted          =   -1  'True
            TabIndex        =   21
            Text            =   "Combo3"
            Top             =   360
            Width           =   5295
         End
         Begin VB.TextBox Text9 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   6360
            MaxLength       =   50
            TabIndex        =   23
            Text            =   "0"
            Top             =   360
            Width           =   1305
         End
         Begin VB.TextBox Text7 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   5520
            MaxLength       =   50
            TabIndex        =   22
            Text            =   "0"
            Top             =   360
            Width           =   825
         End
         Begin VB.Label Label13 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Artículo / Materia Prima"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   120
            TabIndex        =   47
            Top             =   120
            Width           =   1680
         End
         Begin VB.Label Label15 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Cant. Ent."
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   5640
            TabIndex        =   46
            ToolTipText     =   "Cantidad entregada"
            Top             =   120
            Width           =   705
         End
         Begin VB.Label Label16 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Precio Unitario"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   6480
            TabIndex        =   45
            Top             =   120
            Width           =   1035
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
         Left            =   6840
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   20
         Text            =   "0.00"
         Top             =   3480
         Width           =   1425
      End
      Begin VB.Label Label17 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "xxxxxxxxxx"
         ForeColor       =   &H000000C0&
         Height          =   195
         Left            =   120
         TabIndex        =   42
         Top             =   4000
         Width           =   720
      End
      Begin VB.Label Label22 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "#"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   5040
         TabIndex        =   54
         Top             =   3480
         Width           =   105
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
         Left            =   5880
         TabIndex        =   43
         Top             =   3480
         Width           =   975
      End
   End
   Begin VB.Frame Frame4 
      Height          =   855
      Left            =   240
      TabIndex        =   29
      Top             =   6000
      Width           =   8895
      Begin VB.CommandButton Command3D2 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   1560
         Picture         =   "remitos.frx":862E
         Style           =   1  'Graphical
         TabIndex        =   59
         ToolTipText     =   "Cancelar las modificaciones"
         Top             =   240
         Width           =   810
      End
      Begin VB.CommandButton Command3D1 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   720
         Picture         =   "remitos.frx":8938
         Style           =   1  'Graphical
         TabIndex        =   58
         ToolTipText     =   "Guardar los cambios"
         Top             =   240
         Width           =   810
      End
      Begin VB.CommandButton Command3D3 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   2400
         Picture         =   "remitos.frx":89B9
         Style           =   1  'Graphical
         TabIndex        =   57
         ToolTipText     =   "Borrar"
         Top             =   240
         Width           =   810
      End
      Begin VB.CommandButton Command3D4 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   7320
         Picture         =   "remitos.frx":8F43
         Style           =   1  'Graphical
         TabIndex        =   56
         ToolTipText     =   "Consultar"
         Top             =   240
         Width           =   810
      End
      Begin VB.CommandButton Command4 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   6480
         Picture         =   "remitos.frx":9945
         Style           =   1  'Graphical
         TabIndex        =   55
         ToolTipText     =   "Imprimir"
         Top             =   240
         Width           =   810
      End
      Begin VB.CommandButton Command5 
         Appearance      =   0  'Flat
         Caption         =   "&Carga"
         Height          =   495
         Left            =   4440
         Picture         =   "remitos.frx":A347
         Style           =   1  'Graphical
         TabIndex        =   51
         ToolTipText     =   "Carga del camión"
         Top             =   240
         Width           =   1245
      End
   End
   Begin ComctlLib.TabStrip TabStrip1 
      Height          =   5655
      Left            =   240
      TabIndex        =   24
      Top             =   240
      Width           =   8895
      _ExtentX        =   15690
      _ExtentY        =   9975
      _Version        =   327682
      BeginProperty Tabs {0713E432-850A-101B-AFC0-4210102A8DA7} 
         NumTabs         =   2
         BeginProperty Tab1 {0713F341-850A-101B-AFC0-4210102A8DA7} 
            Caption         =   "Datos del Remito"
            Object.Tag             =   ""
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {0713F341-850A-101B-AFC0-4210102A8DA7} 
            Caption         =   "Artículos entregados"
            Object.Tag             =   ""
            ImageVarType    =   2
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
End
Attribute VB_Name = "Remitos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim CurFrame As Integer
Dim Fila As Long
Dim Clte As Recordset
Dim Transp As Recordset
Dim TIva As Recordset
Dim Artic As Recordset
Dim Remito As Recordset
Dim Mater As Recordset
Dim ItRem As Recordset
Dim Contador As Recordset
Dim OC As Recordset
Dim ItOC As Recordset
Dim VtOC As Recordset
Dim Stock As Recordset
Dim HiStock As Recordset
Dim StoA As Recordset
Dim MovA As Recordset
Dim StoM As Recordset
Dim MovM As Recordset
Dim qChq As QueryDef
Dim sChq As Recordset
Dim qIns As QueryDef
Dim rIns As Recordset

Dim MatOC()
Dim FilOC As Long
Dim Permiso As String
Dim op As String * 1
Dim tip As String * 1
Private Sub ActItems()
    ItOC.Index = "Nro+Art"
    'Totalizo ítems
    xCons = "OC Items Totalizados"
    Set qIT = DB.QueryDefs(xCons)
    For o = 0 To FilOC - 1
        qIT!Nro = MatOC(o)
        Set sIT = qIT.OpenRecordset(dbOpenSnapshot)
        If sIT.RecordCount > 0 Then
            sIT.MoveFirst
            Do Until sIT.EOF
                ItOC.Seek "=", sIT("Nro-OC"), sIT("Articulo")
                If Not ItOC.NoMatch Then
                    ItOC.Edit
                    ItOC("Cant-Ent") = sIT("SumaDeCant-Ent")
                    ItOC.Update
                End If
                sIT.MoveNext
            Loop
        End If
    Next o
End Sub

Private Sub AgregarItem()
    ApagarCampos
    PrenderBotones
    
    If op = "A" Then
        If mFils < 0 Then mFils = 0
        mFils = mFils + 1
        ReDim Preserve Matriz(mCols, mFils)
        '--------------------
        Matriz(0, mFils - 1) = Combo3.Text
        Matriz(1, mFils - 1) = Combo3.Tag
        Matriz(2, mFils - 1) = 0
        Matriz(3, mFils - 1) = Text7
        Matriz(4, mFils - 1) = ADecimal(gbSepDec, CDbl(Text9.Text))
        Matriz(5, mFils - 1) = ADecimal(gbSepDec, CDbl(Text7.Text) * CDbl(Text9.Text))
        Matriz(6, mFils - 1) = 0
        Matriz(7, mFils - 1) = 0
        Matriz(8, mFils - 1) = mFils - 1
        Matriz(13, mFils - 1) = tip
        'Text8 = Format(Val(Text8) + Val(Matriz(5, mFils - 1)), "Fixed")
        Text8.Text = Format(CDbl(Text8.Text) + CDbl(Matriz(5, mFils - 1)), "#,###,##0.000")
        '--------------------
    Else
        Matriz(0, Fila) = Combo3.Text
        Matriz(1, Fila) = Combo3.Tag
        Matriz(2, Fila) = 0
        Matriz(3, Fila) = Text7
        Matriz(4, Fila) = ADecimal(gbSepDec, CDbl(Text9.Text))
        Matriz(5, Fila) = ADecimal(gbSepDec, CDbl(Text7.Text) * CDbl(Text9.Text))
        'Text8 = Format(Val(Text8) + Val(Matriz(5, Fila)), "Fixed")
        Text8 = Format(CDbl(Text8.Text) + CDbl(Matriz(5, Fila)), "#,###,##0.000")
    End If
    DBGrid1.Refresh
    DBGrid1.Enabled = True
    Text13 = ""
End Sub

Private Sub Alta()
    Command3D1.Enabled = True
    Command3D2.Enabled = True
    Command3D3.Enabled = False
    Command3D4.Enabled = False
    Label1.Visible = True
    '-----------------------------------------------------
    Command1.Enabled = True
    Command2.Enabled = True
    Command3.Enabled = True
    '-----------------------------------------------------
    Combo1.SetFocus '<<<
End Sub



Private Sub CheqEstado()
    'Chequeo el estado de las OC
    OC.Index = "Nro-Int"
    Set sChq = Nothing
    Set qChq = DB.QueryDefs("Chequeo Estado OC")
    For o = 0 To FilOC - 1
        qChq!Nro = MatOC(o)
        Set sChq = qChq.OpenRecordset(dbOpenSnapshot)
        If sChq.RecordCount > 0 Then
            With sChq
                'Me fijo si está Pendiente
                Criterio = "[Cant-Ent] > 0"
                .MoveFirst
                'Encuentra el primer registro que coincide con la cadena de búsqueda.
                .FindFirst Criterio
                If .NoMatch Then
                    'Ninguna cantidad entregada > 0 -> OC Pdte.
                    OC.Seek "=", MatOC(o)
                    If Not OC.NoMatch Then
                        OC.Edit
                        OC("Estado") = "P"
                        OC.Update
                    End If
                Else
                    'Encontró alguna entrega -> Puede ser Total o Parcial
                    'Me fijo si hay alguna cantidad menor a la total
                    .MoveFirst
                    Criterio = "Cantidad > [Cant-Ent]"
                    .FindFirst Criterio
                    If .NoMatch Then
                        'Se entregó todo -> OC entregada totalmente
                        OC.Seek "=", MatOC(o)
                        If Not OC.NoMatch Then
                            OC.Edit
                            OC("Estado") = "ET"
                            OC.Update
                        End If
                    Else
                        'Algo quedó sin entregar -> OC parcialmente entregada
                        OC.Seek "=", MatOC(o)
                        If Not OC.NoMatch Then
                            OC.Edit
                            OC("Estado") = "EP"
                            OC.Update
                        End If
                    End If
                End If
            End With
        End If
    Next o
End Sub
Private Sub ChequeoOC()
    For i = 0 To FilOC - 1
        If Val(MatOC(i)) = gOC Then
            EncontroVal = 1
            MsgBox "La OC ya fue seleccionada", vbCritical
            Exit Sub
        End If
    Next i
End Sub

Private Sub DatosClte()
    Clte.Index = "Codigo"
    Clte.Seek "=", Combo1.Tag
    If Not Clte.NoMatch Then
        If Clte("Direccion") <> "" Then Text2 = Clte("Direccion")
        If Clte("Telefono") <> "" Then Text4 = Clte("Telefono")
        If Clte("Fax") <> "" Then Text5 = Clte("Fax")
        Traigo Me, TIva, "Codigo", Clte("Iva"), "Descripcion", Text3
        If Clte("Cuit") <> "" Then Text6 = Clte("Cuit")
    End If
End Sub

Private Sub Grabar()
    If IntText1.Text = 0 Then
        If InStr(Permiso, "A") = 0 Then
            MsgBox "No tiene autorización para dar de Alta", vbCritical
            Exit Sub
        End If
    Else
        If InStr(Permiso, "M") = 0 Then
            MsgBox "No tiene autorización para Modificar", vbCritical
            Exit Sub
        End If
    End If
        
    'Deshabilito el handler porque sino no puedo actualizar stocks ni ítems
    'On Error GoTo ErrorHandler
    'DBengine.BeginTrans
    If IntText1.Text = 0 Then
        'Contador------------------------
        Contador.MoveFirst
        X = Contador("Ultimo")
        X = X + 1
        Contador.Edit
        Contador("Ultimo") = X
        Contador.Update
        IntText1.Text = X
        '--------------------------------
        Remito.AddNew
        Remito("Nro-Int") = IntText1   '<<<
    Else
        Remito.Index = "Nro-Int"    '<<<
        Remito.Seek "=", Trim(IntText1)     '<<<
        Remito.Edit '<<<
    End If
    'Campos <<< --------------------------
    If IsDate(DateText1) Then
        Remito("Fecha") = DateText1
    Else
        Remito("Fecha") = Null
    End If
    Remito("Cliente") = Trim(Combo1.Tag)
    Remito("Imp-Total") = CDbl(Text8)
    Remito("Bultos") = Val(Text10)
    If Combo2.Tag <> "" Then
        Remito("Transportista") = Trim(Combo2.Tag)
    Else
        Remito("Transportista") = Null
    End If
    Remito("Chofer") = Text11.Text
    Remito("Patente") = Text12.Text
    Remito("Patente_Acoplado") = Text14.Text
    Remito("Estado") = "P"
    If Check1.Value = 0 Then
        Remito("No-Facturar") = "F"
    Else
        Remito("No-facturar") = "V"
    End If
    Remito.Update  '<<<
    '---------------------------------------------
    ItOC.Index = "Nro+Art"
    OC.Index = "Nro-Int"
    Stock.Index = "Articulo"
    HiStock.Index = "Fecha+Art"
    StoA.Index = "Articulo"
    StoM.Index = "Material"
        
    'Ítems
    If Label1.Visible = False Then
        'Antes de borrar los ítems del Remito
        'tengo que recomponer la OC si corresponde
        'Set rstStk = DB.OpenRecordset("SELECT Articulo, Cantidad, IdItem_OC FROM [Remitos Items] WHERE [Nro-Rem] = " & IntText1.Text)
        Set rststk = DB.OpenRecordset("SELECT Articulo, Cantidad, IdItem_OC FROM [Remitos Items] WHERE [Nro-Rem] = " & IntText1.Text)
        If rststk.RecordCount > 0 Then
            rststk.MoveFirst
            Do Until rststk.EOF
                VtOC.Index = "Id"
                VtOC.Seek "=", rststk("IdItem_OC")
                If Not VtOC.NoMatch Then
                    CE = CDbl(VtOC("Cant-Ent")) - rststk("Cantidad")
                    If CDbl(CE) < 0 Then CE = 0
                    VtOC.Edit
                    VtOC("Cant-Ent") = CE
                    VtOC.Update
                End If
                rststk.MoveNext
            Loop
        End If
        Set rststk = Nothing
        
        DB.Execute "Delete * from [REMITOS ITEMS] where [NRO-REM]= " & IntText1
        
        'Primero repongo stock previo ...
        '(de artículos)
        Set rststk = DB.OpenRecordset("SELECT Articulo, Cantidad FROM Stock_Art_Mov where REMITO = " & IntText1)
        If rststk.RecordCount > 0 Then
            rststk.MoveFirst
            Do Until rststk.EOF
                Stock.Seek "=", rststk("Articulo")
                If Stock.NoMatch Then
                    Stock.AddNew
                    Stock("Articulo") = rststk("Articulo")
                    Stock("Stock-Ini") = rststk("Cantidad")
                    Stock("Stock-Act") = rststk("Cantidad")
                    Stock.Update
                Else
                    Stock.Edit
                    Stock("Stock-Act") = Stock("Stock-Act") + rststk("Cantidad")
                    Stock.Update
                End If
                        
                StoA.Seek "=", rststk("Articulo")
                If StoA.NoMatch Then
                    StoA.AddNew
                    StoA("Articulo") = rststk("Articulo")
                    StoA("Cantidad") = rststk("Cantidad")
                    StoA("Fecha") = DateText1
                    StoA.Update
                Else
                    StoA.Edit
                    Can = StoA("Cantidad") + rststk("Cantidad")
                    StoA("Cantidad") = Can
                    If DateValue(DateText1) > DateValue(StoA("Fecha")) Then StoA("Fecha") = DateText1
                    StoA.Update
                End If
                rststk.MoveNext
            Loop
        End If
        Set rststk = Nothing
        
        '(de materiales)
        Set rststk = DB.OpenRecordset("SELECT Material, Cantidad FROM Stock_MP_Mov where IDREM_VTA = " & IntText1)
        If rststk.RecordCount > 0 Then
            rststk.MoveFirst
            Do Until rststk.EOF
                StoM.Seek "=", rststk("Material")
                If StoM.NoMatch Then
                    StoM.AddNew
                    StoM("Material") = rststk("Material")
                    StoM("Cantidad") = Abs(rststk("Cantidad"))  'Le pongo abs xq las salidas en materiales estan negativas
                    StoM("Fecha") = DateText1
                    StoM.Update
                Else
                    StoM.Edit
                    Can = StoM("Cantidad") + Abs(rststk("Cantidad"))
                    StoM("Cantidad") = Can
                    If DateValue(DateText1) > DateValue(StoM("Fecha")) Then StoM("Fecha") = DateText1
                    StoM.Update
                End If
            
                rststk.MoveNext
            Loop
        End If
        Set rststk = Nothing
        
        '... y luego borro los mov. de stock viejos
        DB.Execute "Delete * from STOCK_ART_MOV where REMITO = " & IntText1
        DB.Execute "Delete * from STOCK_MP_MOV where IDREM_VTA = " & IntText1
    End If
    
    For i = 0 To mFils - 1
        If CDbl(Matriz(3, i)) > 0 Then
        
            ItRem.AddNew
            ItRem("Nro-Rem") = IntText1
            ItRem("Cantidad") = CDbl(Matriz(3, i))
            ItRem("Imp-Unit") = CDbl(Matriz(4, i))
            ItRem("Imp-Total") = CDbl(Matriz(5, i))
            ItRem("Nro-OC") = Matriz(6, i)
            ItRem("IdItem_OC") = Matriz(9, i)

            Select Case Matriz(13, i)
                Case "A"
                    ItRem("Articulo") = Matriz(1, i)
                    ItRem("Material") = 0
                    ItRem("Prod_elaborado") = "N"
                Case "M"
                    ItRem("Articulo") = 0
                    ItRem("Material") = Matriz(1, i)
                    ItRem("Prod_elaborado") = "N"
                Case "H"
                    ItRem("Articulo") = Matriz(1, i)
                    ItRem("Material") = 0
                    ItRem("Prod_elaborado") = "S"
            End Select
            ItRem.Update
            
            '---------------------------------------------
            'Descargo OC
            '(Vencimientos)
            VtOC.Index = "Id"
            VtOC.Seek "=", Matriz(9, i)
            If Not VtOC.NoMatch Then
                'Chequeo x si entrega más de lo pedido
                CP = VtOC("Cantidad")
                CE = CDbl(VtOC("Cant-Ent")) + CDbl(Matriz(3, i))
                If CDbl(CE) > CDbl(CP) Then CE = CP
                VtOC.Edit
                VtOC("Cant-Ent") = CE
                VtOC.Update
            End If
            '---------------------------------------------
            'Actualizo stock
            '(de artículos)
            If Matriz(13, i) = "A" Then
                Stock.Seek "=", Matriz(1, i)
                If Stock.NoMatch Then
                    MsgBox "No se pudo actualizar el stock del artículo " & Matriz(0, i), vbCritical
                Else
                    Stock.Edit
                    S = Stock("Stock-Act") - CDbl(Matriz(3, i))
                    If S < 0 Then
                        MsgBox "Se entregaron más artículos de los existentes en stock!", vbCritical, Trim(Matriz(0, i))
                        Stock("Stock-Act") = 0
                    Else
                        Stock("Stock-Act") = Stock("Stock-Act") - CDbl(Matriz(3, i))
                    End If
                    Stock.Update
                    Hay = Stock("Stock-Act")
                    '------------------------------------
                    'Actualizo stock histórico
                    HiStock.Seek "=", Date, Matriz(1, i)
                    If HiStock.NoMatch Then
                        HiStock.AddNew
                        HiStock("Fecha") = Date
                        HiStock("Articulo") = Matriz(1, i)
                        HiStock("Lista") = gListaC
                    Else
                        HiStock.Edit
                    End If
                    HiStock("Stock") = Hay
                    HiStock.Update
                End If
                '---------------------------------------------
                '25/11/04 - Movimientos de stock
                StoA.Seek "=", Matriz(1, i)
                If StoA.NoMatch Then
                    StoA.AddNew
                    StoA("Articulo") = Matriz(1, i)
                    StoA("Cantidad") = Hay
                    StoA("Fecha") = DateText1
                    StoA.Update
                Else
                    StoA.Edit
                 '   Can = StoA("Cantidad") + CantidadBorrada - cdbl(Matriz(3, i))
                    Can = StoA("Cantidad") - CDbl(Matriz(3, i))
                    If Can < 0 Then Can = 0
                    StoA("Cantidad") = Can
                    If DateValue(DateText1) > DateValue(StoA("Fecha")) Then StoA("Fecha") = DateText1
                    StoA.Update
                End If
                        
                MovA.AddNew
                MovA("Articulo") = Matriz(1, i)
                MovA("Cantidad") = CDbl(Matriz(3, i))
                MovA("Fecha") = DateText1
                MovA("Remito") = IntText1
                MovA("Lote_Prod") = 0
                MovA("Tipo_mov") = "R"
                MovA("Sentido") = "S"
                MovA.Update
            End If
            
            '(de materiales)
            If Matriz(13, i) = "M" Then
                StoM.Seek "=", Matriz(1, i)
                If StoM.NoMatch Then
                    StoM.AddNew
                    StoM("Material") = Matriz(1, i)
                    StoM("Cantidad") = Hay
                    StoM("Fecha") = DateText1
                    StoM.Update
                Else
                    StoM.Edit
                    Can = StoM("Cantidad") - CDbl(Matriz(3, i))
                    If Can < 0 Then Can = 0
                    StoM("Cantidad") = Can
                    If DateValue(DateText1) > DateValue(StoM("Fecha")) Then StoM("Fecha") = DateText1
                    StoM.Update
                End If
                        
                MovM.AddNew
                MovM("Material") = Matriz(1, i)
                MovM("Cantidad") = CDbl(Matriz(3, i))
                MovM("Fecha") = DateText1
                MovM("Remito") = 0
                MovM("IdRem_Vta") = IntText1
                MovM("IdRem_Obra") = 0
                MovM("Lote_Prod") = 0
                MovM("Tipo_mov") = "V"
                MovM("Sentido") = "S"
                MovM.Update
            End If
            
            '(y de materiales x formula de producto elaborado)
            If Matriz(13, i) = "H" Then
                'Traigo insumos (unidades?)
                qIns!Art = Matriz(1, i)
                Set sIns = qIns.OpenRecordset(dbOpenSnapshot)
                If sIns.RecordCount > 0 Then
                    sIns.MoveFirst
                    Do Until sIns.EOF
                        CantidadVendida = CDbl(Matriz(3, i))
                        MatUsado = sIns("Cantidad") * CantidadVendida
                        'Actualizo stock material
                        StoM.Seek "=", sIns("Material")
                        If StoM.NoMatch Then
                            StoM.AddNew
                            StoM("Material") = sIns("Material")
                            StoM("IdUnidad") = sIns("IdUnidad")
                            StoM("Cantidad") = 0   'porque si no había no puedo restar
                            StoM("Fecha") = DateText1
                            StoM.Update
                        Else
                            StoM.Edit
                            StoM("Cantidad") = IIf(StoM("Cantidad") - MatUsado < 0, 0, StoM("Cantidad") - MatUsado)
                            If DateValue(DateText1) > DateValue(StoM("Fecha")) Then StoM("Fecha") = DateText1
                            StoM.Update
                        End If
                        MovM.AddNew
                        MovM("Material") = sIns("Material")
                        MovM("IdUnidad") = sIns("IdUnidad")
                        MovM("Cantidad") = MatUsado * (-1)
                        If IsDate(DateText1) Then MovM("Fecha") = DateText1
                        MovM("Remito") = 0
                        MovM("IdRem_Vta") = IntText1
                        MovM("IdRem_Obra") = 0
                        MovM("Lote_Prod") = 0
                        MovM("Tipo_mov") = "V"  'Remito por Venta
                        MovM("Sentido") = "S"
                        MovM.Update
                        
                        sIns.MoveNext
                    Loop
                End If
                Set sIns = Nothing
            
            End If
            '---------------------------------------------
        End If
    Next i
    ActItems
    CheqEstado
    
    'DBEngine.CommitTrans
    MsgBox "Remito Nº: " & IntText1, 64
    '-------------------
    'Llamo a pantalla de Impresión
    gDeuda = Val(IntText1)
    ImpYaR.Show 1
    '------------------- <Fin> ---------------------------
     Command3D2_Click
    Exit Sub

ErrorHandler:
    MsgBox "Operación Anulada", 16
    'DBEngine.Rollback
     Command3D2_Click
    Exit Sub
End Sub

Private Sub Limpiar()
    op = ""
    tip = ""
    Erase MatOC
    FilOC = -1
   ' Erase RemBor
   ' FilBor = -1
    Label1.Visible = False
    IntText1.Locked = False: IntText1.Text = 0
    Text1.Text = 0
    Text2.Text = ""
    Text3.Text = ""
    Text4.Text = ""
    Text5.Text = ""
    Text6.Text = ""
    Text10.Text = ""
    Text11.Text = ""
    Text12.Text = ""
    Text13.Text = ""
    Text14.Text = ""
    Text13.Enabled = False
    Check1.Value = 0
    Combo1.Clear: Combo1.Text = "": Combo1.Tag = ""
    BorroFechaL DateText1
    '-------------------------------
    Command3D1.Enabled = False
    Command3D2.Enabled = False
    Command3D3.Enabled = False
    Command3D4.Enabled = True
    '-------------------------------
    Text7 = ""
    Text8 = ADecimal(gbSepDec, 0)
    Text9 = ""
    Combo3.Clear: Combo3.Tag = "": Combo3.Text = ""
    Combo2.Clear: Combo2.Tag = "": Combo2.Text = ""
    Label17.Caption = ""
    ApagarCampos
    Command1.Enabled = False
    Command2.Enabled = False
    Command3.Enabled = False
    Command4.Enabled = False
    Command5.Enabled = False
    mFils = -1
    mCols = 14
    Erase Matriz
    DBGrid1.Enabled = False
    DBGrid1.Refresh
    CurFrame = 1
    TabStrip1.Tabs(1).Selected = True
    Frame1(0).Visible = True
    Frame1(1).Visible = False
End Sub


Private Sub TraerOC()
    Screen.MousePointer = 11
    mCols = 14
    Set Snp = Nothing
    'xCons = "Articulos Pdtes de entrega"
    xCons = "Entregas Pdtes"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Clte = Combo1.Tag
    Qry!Nro = gOC
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        If mFils < 0 Then mFils = 0
        Filas = mFils + Snp.RecordCount
        ReDim Preserve Matriz(mCols, Filas)
        For i = mFils To Filas - 1
            Matriz(0, i) = Snp("Identificacion")
            Matriz(1, i) = Snp("Articulo")
            Matriz(2, i) = Snp("Pdte")
            Matriz(3, i) = 0
            Matriz(4, i) = ADecimal(gbSepDec, Snp("Imp-Unit"))
            Matriz(5, i) = ADecimal(gbSepDec, 0)
            Matriz(6, i) = Snp("Nro-OC")
            Matriz(7, i) = Snp("Numero")
            Matriz(8, i) = i
            Matriz(9, i) = Snp("Id")
            Matriz(10, i) = Snp("Fec-Vto")
            Matriz(11, i) = Snp("Descripcion")
            Matriz(13, i) = "A"     'articulo   ?
            If i < Filas - 1 Then Snp.MoveNext
        Next i
        mFils = Filas
        'Agrego la OC a la matriz
        If FilOC < 0 Then FilOC = 0
        FilOC = FilOC + 1
        ReDim Preserve MatOC(FilOC)
        MatOC(FilOC - 1) = Snp("Nro-OC")
    End If
    DBGrid1.Enabled = True
    DBGrid1.Refresh
    Screen.MousePointer = 0
End Sub

Private Sub TraerDatos()
    Command3D1.Enabled = True
    Command3D2.Enabled = True
    Command3D3.Enabled = True
    Command3D4.Enabled = False
    '-------------------------------------------------------
    'Campos <<<
    IntText1 = Remito("Nro-Int")
    Traigo Me, Clte, "Codigo", Remito("Cliente"), "Razon-Social", Combo1
    DatosClte
    If Remito("Numero") <> "" Then Text1.Text = Format(Remito("Numero"), "00000000")
    If IsDate(Remito("Fecha")) Then DateText1.Text = Format(Remito("Fecha"), "dd/mm/yyyy")
    If Remito("Imp-Total") <> "" Then Text8 = ADecimal(gbSepDec, Remito("Imp-Total"))
    If Remito("Bultos") <> "" Then Text10 = Remito("Bultos")
    Traigo Me, Transp, "Codigo", Remito("Transportista"), "Razon-Social", Combo2
    If Remito("Chofer") <> "" Then Text11 = Remito("Chofer")
    If Remito("Patente") <> "" Then Text12 = Remito("Patente")
    If Remito("Patente_Acoplado") <> "" Then Text14 = Remito("Patente_Acoplado")
    If Remito("No-facturar") = "V" Then Check1.Value = 1
    Command4.Enabled = True
    Command5.Enabled = True
    If Val(Text1) > 0 Then
        'Remito ya impreso. No se puede borrar
       ' Command3D1.Enabled = False
        Command3D3.Enabled = False
    End If
End Sub

Private Sub ValidarDatos()
    If mFils <= 0 Then
        EncontroVal = 1
        MsgBox "No hay artículos seleccionados", vbExclamation
        Exit Sub
    End If
    Hay = 0
    For i = 0 To mFils - 1
        If Val(Matriz(3, i)) > 0 Then
            Hay = 1
            Exit For
        End If
    Next i
    If Hay = 0 Then
        EncontroVal = 1
        MsgBox "No hay artículos seleccionados", vbExclamation
        Exit Sub
    End If
    Valido Me, Clte, "Razon-Social", Combo1.Text, "Codigo", Combo1
    If EncontroVal = 1 Then
        Combo1.Text = ""
        Combo1.Tag = ""
        Combo1.SetFocus
        Exit Sub
    End If
    If Not IsDate(DateText1) Then
        BorroFechaL DateText1
        EncontroVal = 1
        DateText1.SetFocus
        Exit Sub
    End If
    If Combo2.Text <> "" Then
        Valido Me, Transp, "Razon-Social", Combo2.Text, "Codigo", Combo2
        If EncontroVal = 1 Then
            Combo2.Text = ""
            Combo2.Tag = ""
            Combo2.SetFocus
            Exit Sub
        End If
    Else
        Combo2.Tag = ""
    End If
End Sub
Private Sub ValidarItem()
    If tip = "M" Then
        Valido Me, Mater, "Descripcion", Combo3.Text, "Codigo", Combo3
        If EncontroVal = 1 Then
            Combo3.Text = ""
            Combo3.Tag = ""
            Combo3.SetFocus
            Exit Sub
        End If
    Else
        Valido Me, Artic, "Identificacion", Combo3.Text, "Codigo", Combo3
        If EncontroVal = 1 Then
            Combo3.Text = ""
            Combo3.Tag = ""
            Combo3.SetFocus
            Exit Sub
        End If
    End If
    If IsNumeric(Text7) Then
        If CDbl(Text7) <= 0 Then
            EncontroVal = 1
            Text7.SetFocus
            Exit Sub
        End If
    Else
        EncontroVal = 1
        Text7.SetFocus
        Exit Sub
    End If
    If IsNumeric(Text9) Then
        If CDbl(Text9) < 0 Then
            EncontroVal = 1
            Text9.SetFocus
            Exit Sub
        End If
    Else
        EncontroVal = 1
        Text9.SetFocus
        Exit Sub
    End If
End Sub

Private Sub Verificar()
    Remito.Index = "Nro-Int"
    Remito.Seek "=", IntText1
    If Not Remito.NoMatch Then
        If Remito("Estado") = "F" Then
            EncontroVal = 1
            MsgBox "El remito ya fue facturado. No puede borrarse", vbCritical
            Exit Sub
        End If
    End If
End Sub

Private Sub Combo1_GotFocus()
    Foco Combo1
End Sub


Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo1, "Clientes", "Razon-Social", "Codigo", 2, "", Clte '<<<
        If Combo1.Tag <> "" Then
             DatosClte
            DateText1.SetFocus
        End If
    End If
End Sub



Private Sub Combo2_GotFocus()
     Foco Combo2
End Sub


Private Sub Combo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo2.Text <> "" Then
            BCombo Me, Combo2, "Transportistas", "Razon-Social", "Codigo", 2, "", Transp '<<<
            If Combo2.Tag <> "" Then Text11.SetFocus
        Else
            Text11.SetFocus
        End If
    End If
End Sub


Private Sub Combo3_GotFocus()
     Foco Combo3
End Sub


Private Sub Combo3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Select Case tip
            Case "A"
                BCombo Me, Combo3, "Articulos", "IDENTIFICACION", "CODIGO", 2, "Prod_Elaborado = 'N'", Artic '<<<
            Case "M"
                BCombo Me, Combo3, "Materiales", "Descripcion", "CODIGO", 2, "", Mater '<<<
            Case "H"
                BCombo Me, Combo3, "Articulos", "IDENTIFICACION", "CODIGO", 2, "Prod_Elaborado = 'S'", Artic '<<<
        End Select
        If Combo3.Tag <> "" Then Text7.SetFocus
    End If
End Sub


Private Sub Command1_Click()
    gOC = 0
    OCPdtes.Text1.Text = Combo1.Text
    OCPdtes.Text1.Tag = Combo1.Tag
    OCPdtes.Show 1
    If gOC > 0 Then
        EncontroVal = 0
        If FilOC > 0 Then ChequeoOC
        If EncontroVal = 0 Then TraerOC
    End If
End Sub

Private Sub Command2_Click()
    op = "A"
    tip = "A"   'artículo
    PrenderCampos
    ApagarBotones
    Label17.Caption = "Agregando ..."
    Combo3.SetFocus
End Sub

Private Sub Command3_Click()
    op = "B"
    Label17.Caption = "Eliminando ..."
    Text13.Enabled = True
    Text13.Text = ""
    Text13.SetFocus
End Sub


Private Sub Command3D1_Click()
    EncontroVal = 0
     ValidarDatos
    If EncontroVal = 0 Then Grabar
End Sub


Private Sub Command3D2_Click()
     Limpiar
    IntText1.SetFocus
End Sub

Private Sub Command3D3_Click()
    If InStr(Permiso, "B") = 0 Then
        MsgBox "No tiene autorización para Borrar", vbCritical
        Exit Sub
    End If
    
    EncontroVal = 0
    Verificar
    If EncontroVal = 0 Then
        res = MsgBox("¿ Confirma borrar el Remito ?", 36)
        If res = 6 Then
    '        On Error GoTo ErrorHandlerB
    '        DBengine.BeginTrans
            'Hago el proceso contrario
            ItOC.Index = "Nro+Art"
            Stock.Index = "Articulo"
            HiStock.Index = "Fecha+Art"
            For i = 0 To mFils - 1
                'Actualizo OC
                ItOC.Seek "=", Matriz(6, i), Matriz(1, i)
                If Not ItOC.NoMatch Then
                    ItOC.Edit
                    ItOC("Cant-Ent") = ItOC("Cant-Ent") - CDbl(Matriz(3, i))
                    ItOC.Update
                End If
                '23/06/05
                'Actualizo OC VTOS
                VtOC.Index = "Id"
                VtOC.Seek "=", Matriz(9, i)
                If Not VtOC.NoMatch Then
                    VtOC.Edit
                    VtOC("Cant-ent") = VtOC("Cant-Ent") - CDbl(Matriz(3, i))
                    VtOC.Update
                End If
                
                '---------------------------------------------
                'Actualizo stock de artículos
                If Matriz(13, i) = "A" Then
                    Stock.Seek "=", Matriz(1, i)
                    If Stock.NoMatch Then
                        MsgBox "No se pudo actualizar el stock del artículo " & Matriz(0, i), vbCritical
                    Else
                        Stock.Edit
                        Stock("Stock-Act") = Stock("Stock-Act") + CDbl(Matriz(3, i))
                        Stock.Update
                        Hay = Stock("Stock-Act")
                        '------------------------------------
                        'Actualizo stock histórico
                        HiStock.Seek "=", Date, Matriz(1, i)
                        If HiStock.NoMatch Then
                            HiStock.AddNew
                            HiStock("Fecha") = Date
                            HiStock("Articulo") = Matriz(1, i)
                            HiStock("Lista") = gListaC
                        Else
                            HiStock.Edit
                        End If
                        HiStock("Stock") = Hay
                        HiStock.Update
                    End If
                
                    '25/11/04
                    StoA.Index = "Articulo"
                    StoA.Seek "=", Matriz(1, i)
                    If StoA.NoMatch Then
                        StoA.AddNew
                        StoA("Articulo") = Matriz(1, i)
                        StoA("Cantidad") = Hay
                        StoA("Fecha") = DateText1
                        StoA.Update
                    Else
                        StoA.Edit
                        Can = StoA("Cantidad") + CDbl(Matriz(3, i))
                        StoA("Cantidad") = Can
                        If DateValue(DateText1) > DateValue(StoA("Fecha")) Then StoA("Fecha") = DateText1
                        StoA.Update
                    End If
                End If
            Next i
                        
            'Actualizo stock de materiales
            Set rststk = DB.OpenRecordset("SELECT Material, Cantidad FROM Stock_MP_Mov where IDREM_VTA = " & IntText1)
            If rststk.RecordCount > 0 Then
                rststk.MoveFirst
                Do Until rststk.EOF
                    StoM.Seek "=", rststk("Material")
                    If StoM.NoMatch Then
                        StoM.AddNew
                        StoM("Material") = rststk("Material")
                        StoM("Cantidad") = Abs(rststk("Cantidad"))
                        StoM("Fecha") = DateText1
                        StoM.Update
                    Else
                        StoM.Edit
                        Can = StoM("Cantidad") + Abs(rststk("Cantidad"))
                        StoM("Cantidad") = Can
                        If DateValue(DateText1) > DateValue(StoM("Fecha")) Then StoM("Fecha") = DateText1
                        StoM.Update
                    End If
                
                    rststk.MoveNext
                Loop
            End If
            Set rststk = Nothing
            
            CheqEstado
            
            DB.Execute "Delete * from [REMITOS] where [NRO-INT] = " & IntText1
            DB.Execute "Delete * from [REMITOS ITEMS] where [NRO-REM] = " & IntText1
            DB.Execute "Delete * from STOCK_ART_MOV where REMITO = " & IntText1
            DB.Execute "Delete * from STOCK_MP_MOV where IDREM_VTA = " & IntText1
            
     '       DBEngine.CommitTrans
             Command3D2_Click
        Else
            Exit Sub
        End If
    Else
        MsgBox "No puede eliminarse", 16
    End If
    Exit Sub
    
ErrorHandlerB:
    MsgBox "Operación Anulada", 16
    DBEngine.Rollback
     Command3D2_Click
    Exit Sub
End Sub


Private Sub Command3D4_Click()
    gOC = 0
    BusqRem.Show 1
    If gOC > 0 Then
        IntText1 = gOC
         IntText1_KeyPress (13)
    End If
End Sub


Private Sub Command4_Click()
        If InStr(Permiso, "I") = 0 Then
            MsgBox "No tiene autorización para Imprimir", vbCritical
            Exit Sub
        End If
    
    If Val(Text1) > 0 Then
        r = MsgBox("Remito ya impreso. ¿Continúa?", vbYesNo)
        If r <> 6 Then Exit Sub
    End If
    gDeuda = Val(IntText1)
    ImpYaR.Show 1
     Command3D2_Click
End Sub

Private Sub Command5_Click()
    Remito.Index = "Nro-Int"
    Remito.Seek "=", IntText1
    If Not Remito.NoMatch Then
        CargasC.Text3 = ADecimal(gbSepDec, Remito("Imp-Carga"))
        CargasC.IntText1 = IntText1
        CargasC.Text1 = Text1
        CargasC.Text2 = Combo1
        CargasC.Show 1
    End If
End Sub

Private Sub Command6_Click()
    Combo3.Clear
    Combo3.Text = ""
    Combo3.Tag = ""
    Text7 = ""
    Text9 = ""
     ApagarCampos
     PrenderBotones
    If Command1.Enabled = True Then Command1.SetFocus
End Sub

Private Sub Command7_Click()
    op = "M"
    Label17.Caption = "Modificando ..."
    Text13.Enabled = True
    Text13.Text = ""
    Text13.SetFocus
End Sub

Private Sub Command8_Click()
    op = "A"
    tip = "M"   'materia prima
    PrenderCampos
    ApagarBotones
    Label17.Caption = "Agregando ..."
    Combo3.SetFocus
End Sub

Private Sub Command9_Click()
    op = "A"
    tip = "H"   'hormigón elaborado
    PrenderCampos
    ApagarBotones
    Label17.Caption = "Agregando ..."
    Combo3.SetFocus
End Sub


Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText1 <> "" Then
            If IsDate(DateText1) Then
                Text10.SetFocus
            Else
                BorroFechaL DateText1
            End If
        End If
    End If
End Sub


Private Sub DBGrid1_AfterColUpdate(ByVal ColIndex As Integer)
    If ColIndex = 3 Then
        If DBGrid1.Columns(8).Value = mFils - 1 Then
            SendKeys "{UP}", True
        Else
            SendKeys "{DOWN}", True
        End If
        'Parche trucho
        If DBGrid1.Columns(8).Value = 0 Then
            Matriz(3, i) = DBGrid1.Columns(3).Value
            Matriz(5, i) = DBGrid1.Columns(5).Value
        End If
    End If
End Sub

Private Sub DBGrid1_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
    If ColIndex = 3 Then
        If Not IsNumeric(DBGrid1.Columns(3).Value) Then
            Cancel = True
            MsgBox "Debe ingresar un valor numérico"
        Else
            'ESTO LO CAMBIO PORQUE PUEDE ENTREGAR MAS DE LO PEDIDO
'            If Val(DBGrid1.Columns(3).Value) > Val(DBGrid1.Columns(2).Value) Then
          '      Cancel = True
               ' MsgBox "Debe ingresar una cantidad menor"
                '----------------
 '           Else
                'Resto del total el valor anterior
                Text8 = CDbl(Text8) - CDbl(DBGrid1.Columns(5).Value)
                'Calculo el subtotal de la fila
                DBGrid1.Columns(5).Value = DBGrid1.Columns(3).Value * DBGrid1.Columns(4).Value
                'Sumo al total general
                Text8 = CDbl(Text8) + CDbl(DBGrid1.Columns(5).Value)
  '          End If
        End If
    End If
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
    Set Transp = DB.OpenRecordset("Transportistas")
    Set TIva = DB.OpenRecordset("Iva")
    Set Artic = DB.OpenRecordset("Articulos")
    Set Mater = DB.OpenRecordset("Materiales")
    Set Remito = DB.OpenRecordset("Remitos")
    Set ItRem = DB.OpenRecordset("Remitos Items")
    Set Contador = DB.OpenRecordset("Contador Remitos")
    Set OC = DB.OpenRecordset("Ordenes Compra")
    Set ItOC = DB.OpenRecordset("OC Items")
    Set VtOC = DB.OpenRecordset("OC Vtos")
    Set Stock = DB.OpenRecordset("Stocks")
    Set HiStock = DB.OpenRecordset("Stock Historico")
    Set StoA = DB.OpenRecordset("Stock_Art")
        StoA.Index = "Articulo"
    Set MovA = DB.OpenRecordset("Stock_Art_Mov")
    Set StoM = DB.OpenRecordset("Stock_MP")
        StoM.Index = "Material"
    Set MovM = DB.OpenRecordset("Stock_MP_Mov")

    Set qIns = DB.QueryDefs("Detalle_Insumos")


    Limpiar
    Permiso = qPermisos(ByVal gbNivel, "PED02")
End Sub
Private Sub Renumerar()
    For i = 0 To mFils - 1
        Matriz(8, i) = i
    Next i
End Sub


Private Sub ApagarBotones()
    Command1.Enabled = False
    Command2.Enabled = False
    Command3.Enabled = False
End Sub


Private Sub PrenderCampos()
    Text7.Enabled = True
    Text9.Enabled = True
    Combo3.Enabled = True
    
    Command6.Enabled = True
End Sub


Private Sub ApagarCampos()
    Text7.Enabled = False
    Text9.Enabled = False
    Combo3.Enabled = False
    
    Command6.Enabled = False
End Sub


Sub LlenarGrid()
    Screen.MousePointer = 11
    mCols = 14
    mFils = -1
    Erase Matriz
   ' Erase RemBor
    Erase MatOC
    FilOC = 0
    Set Snp = Nothing
    xCons = "Items del Remito"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Nro = IntText1
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        '---------------
        'Matriz de órdenes
        FilOC = 1
        ReDim MatOC(FilOC)
        MatOC(FilOC - 1) = Snp("Nro-OC")
        OCAnt = Snp("Nro-OC")
        '---------------
        mFils = Snp.RecordCount
        ReDim Matriz(mCols, mFils)
        For i = 0 To mFils - 1
            '-----------
            If Snp("Nro-OC") <> OCAnt And Snp("Nro-OC") > 0 Then
                FilOC = FilOC + 1
                ReDim Preserve MatOC(FilOC)
                MatOC(FilOC - 1) = Snp("Nro-OC")
                OCAnt = Snp("Nro-OC")
            End If
            '-----------
            If Snp("Articulo") <> 0 Then
                Matriz(0, i) = Snp("Identificacion")
                Matriz(1, i) = Snp("Articulo")
            Else
                Matriz(0, i) = Snp("Descripcion")
                Matriz(1, i) = Snp("Material")
            End If
            Matriz(2, i) = Snp("Pdte")
            Matriz(3, i) = Snp("Cantidad")
            Matriz(4, i) = ADecimal(gbSepDec, Snp("Imp-Unit"))
            Matriz(5, i) = ADecimal(gbSepDec, Snp("Imp-Total"))
            Matriz(6, i) = Snp("Nro-OC")
            Matriz(7, i) = Snp("Numero")
            Matriz(8, i) = i
            Matriz(9, i) = Snp("IdItem_OC")
            If Snp("Prod_elaborado") = "S" Then
                Matriz(13, i) = "H"
            Else
                If Snp("Articulo") <> 0 Then
                    Matriz(13, i) = "A"
                Else
                    Matriz(13, i) = "M"
                End If
            End If
            If i < mFils - 1 Then Snp.MoveNext
        Next i
    End If
    DBGrid1.Enabled = True
    DBGrid1.Refresh
    Screen.MousePointer = 0
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Erase Matriz
    Erase MatOC
  '  Erase RemBor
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
                IntText1.Text = 0
                IntText1.Locked = True
                Alta
                Exit Sub
            Else
                IntText1.Locked = True
                Label1.Visible = False
                TraerDatos
                LlenarGrid
                Command3D2.SetFocus
            End If
        Else
            IntText1 = 0
        End If
    End If
End Sub


Private Sub TabStrip1_Click()
    If TabStrip1.SelectedItem.Index = CurFrame Then Exit Sub    'No necesita cambiar el marco.
    ' Oculta el marco antiguo y muestra el nuevo.
    Frame1(TabStrip1.SelectedItem.Index - 1).Visible = True
    Frame1(CurFrame - 1).Visible = False
    ' Establece CurFrame al nuevo valor.
    CurFrame = TabStrip1.SelectedItem.Index
End Sub


Private Sub PrenderBotones()
    Command1.Enabled = True
    Command2.Enabled = True
    Command3.Enabled = True
End Sub




Private Sub Text10_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text10) Then
            If CDbl(Text10) > 0 Then Combo2.SetFocus
        Else
            Text10 = ""
        End If
    End If
End Sub


Private Sub Text11_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text12.SetFocus
    End If
End Sub


Private Sub Text12_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text14.SetFocus
    End If
End Sub


Private Sub Text13_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text13.Text = "" Then Exit Sub
        If Not IsNumeric(Text13.Text) Then
            Text13.Text = ""
            Exit Sub
        End If
        If Val(Text13.Text) <= 0 Then
            Text13.Text = ""
            Exit Sub
        End If
        If Val(Text13.Text) > mFils Then
            Text13.Text = ""
            Exit Sub
        End If
        
        Fila = Val(Text13.Text) - 1
               
        If op = "B" Or op = "M" Then
            'Lo puede eliminar o modificar sólo si fue agregado, no si viene de una OC
            If Val(Matriz(6, Fila)) <> 0 Then
                MsgBox "No se puede eliminar o cambiar un artículo traído de una OC", vbCritical
                Text13 = ""
                Exit Sub
            End If
            Text8 = Format(CDbl(Text8) - CDbl(Matriz(5, Fila)), "###,##0.000")
        End If
                
        Combo3.Text = Matriz(0, Fila)
        Combo3.Tag = Matriz(1, Fila)
        Text7.Text = Matriz(3, Fila)
        Text9.Text = Matriz(4, Fila)
        tip = Matriz(13, Fila)
                
        If op = "B" Then
            res = MsgBox("¿Confirma el borrado del artículo " & Matriz(0, Fila) & " ?", 36)
            If res = 6 Then
               
                BorroFilaM DBGrid1, ByVal Fila, Matriz, mFils, mCols
                Renumerar
                
                DBGrid1.Refresh
            Else
                'le agrego de nuevo lo que le habia restado
                Text8 = Format(CDbl(Text8) + CDbl(Matriz(5, Fila)), "###,##0.000")
            End If
            Text13.Text = "": Text13.Enabled = False
            op = ""
            Fila = -1
            
            Combo3.Text = "": Combo3.Tag = ""
            Text7.Text = ""
            Text9.Text = ""
            
            Text13 = ""
            
            If Command2.Enabled = True Then Command2.SetFocus
        Else
            PrenderCampos
            Combo3.SetFocus
        End If
    End If
End Sub


Private Sub Text14_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TabStrip1.Tabs(2).Selected = True
    End If
End Sub

Private Sub Text7_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text7) Then
            If CDbl(Text7) > 0 Then
                Text9.SetFocus
            End If
        Else
            Text7 = ""
        End If
    End If
End Sub


Private Sub Text9_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text9) Then
            If CDbl(Text9) >= 0 Then
                EncontroVal = 0
                ValidarItem
                If EncontroVal = 0 Then
                    AgregarItem
                    Combo3.Clear
                    Combo3.Text = ""
                    Combo3.Tag = ""
                    Text7 = ""
                    Text9 = ""
                    If Command1.Enabled = True Then Command1.SetFocus
                End If
            End If
        Else
            Text9 = ""
        End If
    End If
End Sub


