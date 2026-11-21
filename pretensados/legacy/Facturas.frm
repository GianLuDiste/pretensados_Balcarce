VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "comctl32.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form Facturas 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Facturas a Clientes"
   ClientHeight    =   7200
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9345
   Icon            =   "Facturas.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7200
   ScaleWidth      =   9345
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   5055
      Index           =   0
      Left            =   720
      TabIndex        =   36
      Top             =   720
      Width           =   8055
      Begin VB.CheckBox Check1 
         Caption         =   "&Percibir Ingresos Brutos"
         Height          =   255
         Left            =   2040
         TabIndex        =   3
         Top             =   1800
         Width           =   2175
      End
      Begin VB.Frame Frame5 
         Height          =   1455
         Left            =   5040
         TabIndex        =   58
         Top             =   480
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
            TabIndex        =   64
            Text            =   "Text1"
            ToolTipText     =   "Número Interno"
            Top             =   240
            Width           =   450
         End
         Begin VB.ComboBox Combo3 
            Appearance      =   0  'Flat
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   1560
            Sorted          =   -1  'True
            TabIndex        =   4
            Text            =   "Combo3"
            Top             =   240
            Width           =   735
         End
         Begin VB.ComboBox Combo2 
            Appearance      =   0  'Flat
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   1080
            Sorted          =   -1  'True
            TabIndex        =   5
            Text            =   "Combo2"
            Top             =   600
            Width           =   1215
         End
         Begin VB.TextBox Text12 
            Height          =   285
            Left            =   1080
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   12
            Text            =   "Text12"
            ToolTipText     =   "Nro. impreso de la factura"
            Top             =   960
            Width           =   1215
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
            TabIndex        =   61
            Top             =   960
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
            Left            =   240
            TabIndex        =   60
            Top             =   600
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
            Left            =   240
            TabIndex        =   59
            Top             =   240
            Width           =   315
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "  Datos del Cliente  "
         Height          =   2295
         Left            =   240
         TabIndex        =   42
         Top             =   2400
         Width           =   7335
         Begin VB.TextBox Text3 
            Height          =   285
            Left            =   1440
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   10
            Text            =   "Text3"
            Top             =   1680
            Width           =   2655
         End
         Begin VB.TextBox Text6 
            Height          =   285
            Left            =   4800
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   11
            Text            =   "Text6"
            Top             =   1680
            Width           =   1935
         End
         Begin VB.TextBox Text2 
            Height          =   285
            Left            =   1440
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   7
            Text            =   "Text2"
            Top             =   960
            Width           =   5295
         End
         Begin VB.TextBox Text4 
            Height          =   285
            Left            =   1440
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   8
            Text            =   "Text4"
            Top             =   1320
            Width           =   2655
         End
         Begin VB.TextBox Text5 
            Height          =   285
            Left            =   4800
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   9
            Text            =   "Text5"
            Top             =   1320
            Width           =   1935
         End
         Begin VB.ComboBox Combo1 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   1440
            Sorted          =   -1  'True
            TabIndex        =   6
            Text            =   "Combo1"
            Top             =   480
            Width           =   5295
         End
         Begin VB.Label Label10 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Social"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   600
            TabIndex        =   49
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
            Left            =   600
            TabIndex        =   48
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
            Left            =   4320
            TabIndex        =   47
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
            Left            =   600
            TabIndex        =   46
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
            Left            =   600
            TabIndex        =   45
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
            Left            =   4320
            TabIndex        =   44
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
            Left            =   600
            TabIndex        =   43
            Top             =   435
            Width           =   465
         End
      End
      Begin VB.TextBox IntText1 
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
         Left            =   1440
         TabIndex        =   0
         Text            =   "0"
         ToolTipText     =   "Número Interno"
         Top             =   720
         Width           =   1095
      End
      Begin MSMask.MaskEdBox DateText1 
         Height          =   300
         Left            =   1440
         TabIndex        =   1
         ToolTipText     =   "Fecha de la factura"
         Top             =   1320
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
         Left            =   3480
         TabIndex        =   2
         ToolTipText     =   "Fecha de vencimiento"
         Top             =   1320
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
         Caption         =   "Fec.Vto."
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   2760
         TabIndex        =   57
         Top             =   1320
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
         Left            =   840
         TabIndex        =   41
         Top             =   1320
         Width           =   450
      End
      Begin VB.Label Label14 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "< 0 = Nueva >"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2880
         TabIndex        =   39
         Top             =   720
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
         Left            =   600
         TabIndex        =   38
         Top             =   720
         Width           =   780
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "- NUEVA FACTURA -"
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
         Left            =   5160
         TabIndex        =   37
         Top             =   120
         Visible         =   0   'False
         Width           =   2040
      End
   End
   Begin VB.Frame Frame4 
      Height          =   855
      Left            =   240
      TabIndex        =   40
      Top             =   6120
      Width           =   8895
      Begin VB.CommandButton Command3D4 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   6720
         Picture         =   "Facturas.frx":23D2
         Style           =   1  'Graphical
         TabIndex        =   27
         ToolTipText     =   "Consultar"
         Top             =   240
         Width           =   930
      End
      Begin VB.CommandButton Command3D3 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   2280
         Picture         =   "Facturas.frx":2DD4
         Style           =   1  'Graphical
         TabIndex        =   25
         ToolTipText     =   "Borrar"
         Top             =   240
         Width           =   930
      End
      Begin VB.CommandButton Command3D1 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   360
         Picture         =   "Facturas.frx":335E
         Style           =   1  'Graphical
         TabIndex        =   23
         ToolTipText     =   "Guardar los cambios"
         Top             =   240
         Width           =   930
      End
      Begin VB.CommandButton Command3D2 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   1320
         Picture         =   "Facturas.frx":33DF
         Style           =   1  'Graphical
         TabIndex        =   24
         ToolTipText     =   "Cancelar las modificaciones"
         Top             =   240
         Width           =   930
      End
      Begin VB.CommandButton Command5 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   7680
         Picture         =   "Facturas.frx":36E9
         Style           =   1  'Graphical
         TabIndex        =   28
         ToolTipText     =   "Buscar"
         Top             =   240
         Width           =   930
      End
      Begin VB.CommandButton Command4 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   5760
         Picture         =   "Facturas.frx":3C73
         Style           =   1  'Graphical
         TabIndex        =   26
         Top             =   240
         Width           =   930
      End
   End
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   5475
      Index           =   1
      Left            =   360
      TabIndex        =   50
      Top             =   600
      Width           =   8655
      Begin VB.CommandButton Command7 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   960
         Picture         =   "Facturas.frx":4675
         Style           =   1  'Graphical
         TabIndex        =   15
         ToolTipText     =   "Traer rem. obra"
         Top             =   3360
         Width           =   855
      End
      Begin VB.TextBox Text17 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   4200
         TabIndex        =   66
         Text            =   "0"
         Top             =   3480
         Width           =   495
      End
      Begin VB.CommandButton Command3 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   3240
         Picture         =   "Facturas.frx":4BFF
         Style           =   1  'Graphical
         TabIndex        =   18
         ToolTipText     =   "Eliminar ítem"
         Top             =   3360
         Width           =   735
      End
      Begin VB.CommandButton Command6 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   2520
         Picture         =   "Facturas.frx":5189
         Style           =   1  'Graphical
         TabIndex        =   17
         ToolTipText     =   "Modificar ítem"
         Top             =   3360
         Width           =   735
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
         Left            =   6120
         MaxLength       =   50
         TabIndex        =   32
         Text            =   "0.00"
         Top             =   3600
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
         Left            =   6960
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   34
         Text            =   "0.00"
         Top             =   3840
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
         Left            =   6960
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   33
         Text            =   "0.00"
         Top             =   3600
         Width           =   1545
      End
      Begin VB.TextBox Text16 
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
         Left            =   6120
         MaxLength       =   50
         TabIndex        =   30
         Text            =   "0.00"
         Top             =   3360
         Width           =   825
      End
      Begin VB.TextBox Text11 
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
         Left            =   6960
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   31
         Text            =   "0.00"
         Top             =   3360
         Width           =   1545
      End
      Begin MSDBGrid.DBGrid DBGrid1 
         Height          =   2775
         Left            =   120
         OleObjectBlob   =   "Facturas.frx":5713
         TabIndex        =   13
         Top             =   240
         Width           =   8415
      End
      Begin VB.CommandButton Command1 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   120
         Picture         =   "Facturas.frx":6DD9
         Style           =   1  'Graphical
         TabIndex        =   14
         ToolTipText     =   "Traer remito"
         Top             =   3360
         Width           =   855
      End
      Begin VB.Frame Frame2 
         Height          =   1215
         Left            =   0
         TabIndex        =   53
         Top             =   4200
         Width           =   8535
         Begin VB.ComboBox Combo4 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   240
            Sorted          =   -1  'True
            TabIndex        =   20
            Text            =   "Combo4"
            Top             =   720
            Width           =   5415
         End
         Begin VB.TextBox Text10 
            Height          =   285
            Left            =   240
            MaxLength       =   50
            TabIndex        =   19
            Text            =   "Text10"
            Top             =   360
            Width           =   5385
         End
         Begin VB.TextBox Text9 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   6960
            MaxLength       =   50
            TabIndex        =   22
            Text            =   "0"
            Top             =   600
            Width           =   1305
         End
         Begin VB.TextBox Text7 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   5880
            MaxLength       =   50
            TabIndex        =   21
            Text            =   "0"
            Top             =   600
            Width           =   825
         End
         Begin VB.Label Label13 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Descripción"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   240
            TabIndex        =   56
            Top             =   120
            Width           =   840
         End
         Begin VB.Label Label15 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Cant. Ent."
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   6000
            TabIndex        =   55
            ToolTipText     =   "Cantidad entregada"
            Top             =   360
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
            Left            =   7080
            TabIndex        =   54
            Top             =   360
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
         Left            =   6960
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   29
         Text            =   "0.00"
         Top             =   3120
         Width           =   1545
      End
      Begin VB.CommandButton Command2 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   1800
         Picture         =   "Facturas.frx":7363
         Style           =   1  'Graphical
         TabIndex        =   16
         ToolTipText     =   "Agregar ítem"
         Top             =   3360
         Width           =   735
      End
      Begin VB.Label Label24 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "#"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   4080
         TabIndex        =   67
         Top             =   3480
         Width           =   105
      End
      Begin VB.Label Label23 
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
         Left            =   4800
         TabIndex        =   65
         Top             =   3360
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
         Left            =   4800
         TabIndex        =   63
         Top             =   3840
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
         Left            =   4800
         TabIndex        =   62
         Top             =   3600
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
         Left            =   4800
         TabIndex        =   52
         Top             =   3120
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
         Left            =   120
         TabIndex        =   51
         Top             =   4040
         Width           =   720
      End
   End
   Begin ComctlLib.TabStrip TabStrip1 
      Height          =   5895
      Left            =   240
      TabIndex        =   35
      Top             =   240
      Width           =   8895
      _ExtentX        =   15690
      _ExtentY        =   10398
      _Version        =   327682
      BeginProperty Tabs {0713E432-850A-101B-AFC0-4210102A8DA7} 
         NumTabs         =   2
         BeginProperty Tab1 {0713F341-850A-101B-AFC0-4210102A8DA7} 
            Caption         =   "Datos de la Factura"
            Object.Tag             =   ""
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {0713F341-850A-101B-AFC0-4210102A8DA7} 
            Caption         =   "Detalle"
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
Attribute VB_Name = "Facturas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim CurFrame As Integer
Dim Fila As Long
Dim Clte As Recordset
Dim TIva As Recordset
Dim Artic As Recordset
Dim Factura As Recordset
Dim ItFac As Recordset
Dim CC As Recordset
Dim Contador As Recordset
Dim Remito As Recordset
Dim RemObra As Recordset
Dim Sucur As Recordset
Dim qChq As QueryDef
Dim sChq As Recordset
Dim MatRem()
Dim filRem As Long
Dim MatRemO()
Dim filRemO As Long

Dim Permiso As String
Dim op As String * 1
Private Sub AgregarItem()
    ApagarCampos
    PrenderBotones
    
    If op = "A" Then
        If mFils < 0 Then mFils = 0
        mFils = mFils + 1
        ReDim Preserve Matriz(mCols, mFils)
        '--------------------
        If Combo4.Tag <> "" Then
            Matriz(0, mFils - 1) = Combo4.Text
            Matriz(1, mFils - 1) = Combo4.Tag
            Matriz(9, mFils - 1) = "A"
        Else
            Matriz(0, mFils - 1) = Text10
            Matriz(1, mFils - 1) = 0
            Matriz(9, mFils - 1) = "O"
        End If
        Matriz(2, mFils - 1) = Text7
        Matriz(3, mFils - 1) = ADecimal(gbSepDec, CDbl(Text9))
        Matriz(4, mFils - 1) = ADecimal(gbSepDec, CDbl(Text7) * CDbl(Text9))
        Matriz(5, mFils - 1) = 0
        Matriz(6, mFils - 1) = 0
        Matriz(7, mFils - 1) = mFils - 1
        'Totales-------------
        Text8 = ADecimal(gbSepDec, CDbl(Text8) + CDbl(Matriz(4, mFils - 1)))
    Else
        If Combo4.Tag <> "" Then
            Matriz(0, Fila) = Combo4.Text
            Matriz(1, Fila) = Combo4.Tag
            Matriz(9, mFils - 1) = "A"
        Else
            Matriz(0, Fila) = Text10
            Matriz(1, Fila) = 0
            Matriz(9, mFils - 1) = "O"
        End If
        Matriz(2, Fila) = Text7
        Matriz(3, Fila) = ADecimal(gbSepDec, CDbl(Text9))
        Matriz(4, Fila) = ADecimal(gbSepDec, CDbl(Text7) * CDbl(Text9))
        Matriz(5, Fila) = 0
        Matriz(6, Fila) = 0
        
        Text8 = ADecimal(gbSepDec, CDbl(Text8) + CDbl(Matriz(4, Fila)))
    End If
    
    t = CDbl(Text8) * CDbl(Text13) / 100
    Text14 = ADecimal(gbSepDec, t)
    Text15 = ADecimal(gbSepDec, t + CDbl(Text8))
    'Percepción I.I.B.B.
    If Check1.Value = 1 Then
        t = CDbl(Text8) * CDbl(Text16) / 100
        Text11 = ADecimal(gbSepDec, t)
        Text15 = ADecimal(gbSepDec, t + CDbl(Text15))
    Else
        Text16 = ADecimal(gbSepDec, 0)
        Text11 = ADecimal(gbSepDec, 0)
    End If
    '--------------------
    Text17.Text = "": Text17.Enabled = False
    DBGrid1.Refresh
    DBGrid1.Enabled = True
End Sub

Private Sub Alta()
    Command3D1.Enabled = True
    Command3D2.Enabled = True
    Command3D3.Enabled = False
    Command3D4.Enabled = False
    Command5.Enabled = False
    Label1.Visible = True
    '-----------------------------------------------------
    Command1.Enabled = True
    Command2.Enabled = True
    Command3.Enabled = False
    '-----------------------------------------------------
    DateText1.SetFocus '<<<
End Sub

Private Sub ChequearRem()
    For i = 0 To filRem - 1
        If Val(MatRem(i)) = gOC Then
            EncontroVal = 1
            MsgBox "El Remito ya fue seleccionado", vbCritical
            Exit Sub
        End If
    Next i
End Sub
Private Sub ChequearRemO()
    For i = 0 To filRemO - 1
        If Val(MatRemO(i)) = gOC Then
            EncontroVal = 1
            MsgBox "El Remito ya fue seleccionado", vbCritical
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
    'Deshabilito el handler?
'    On Error GoTo ErrorHandler
    'DBengine.BeginTrans
    If IntText1.Text = 0 Then
        If InStr(Permiso, "A") = 0 Then
            MsgBox "No tiene autorización para dar de Alta", vbCritical
            Exit Sub
        End If
    
        'Contador------------------------
        Contador.MoveFirst
        X = Contador("Ultimo")
        X = X + 1
        Contador.Edit
        Contador("Ultimo") = X
        Contador.Update
        IntText1.Text = X
        '--------------------------------
        Factura.AddNew
        Factura("Nro-Int") = IntText1   '<<<
    Else
        If InStr(Permiso, "M") = 0 Then
            MsgBox "No tiene autorización para Modificar", vbCritical
            Exit Sub
        End If

        Factura.Index = "Nro-Int"    '<<<
        Factura.Seek "=", Trim(IntText1)     '<<<
        Factura.Edit '<<<
    End If
    'Cabecera <<< --------------------------
    Factura("Cliente") = Trim(Combo1.Tag)
    If IsDate(DateText1) Then
        Factura("Fecha") = DateText1
    Else
        Factura("Fecha") = Null
    End If
    Factura("Letra") = Combo3.Text
    Factura("Sucursal") = Combo2.Text
    If IsDate(DateText2) Then
        Factura("Fecha-Vto") = DateText2
    Else
        Factura("Fecha-Vto") = Null
    End If
    Factura("Importe-Total") = CDbl(Text8)
    Factura("Importe-Neto") = CDbl(Text15)
    Factura("Porc-Iva") = CDbl(Text13)
    Factura("Importe-Iva") = CDbl(Text14)
    Factura("Porc-IIBB") = CDbl(Text16)
    Factura("Importe-IIBB") = CDbl(Text11)
    Factura("Doc") = "FA"
    Factura("Mov_Int") = IIf(Combo3.Text = "X", "S", "N")
    Factura.Update  '<<<
    'Ítems <<< ---------------------------------------------
    If Label1.Visible = False Then
        'Desmarco los antiguos remitos facturados
    
    
        'Traer los números de los ítems
        'y hacer lo mismo al borrar xq es mas seguro
     
        DB.Execute "Delete * from [FACTURAS ITEMS] where [NRO-INT]= " & IntText1
    End If
    For i = 0 To mFils - 1
        ItFac.AddNew
        ItFac("Nro-Int") = IntText1
        ItFac("Cliente") = Combo1.Tag
        If Matriz(9, i) = "A" Then
            ItFac("Articulo") = Matriz(1, i)
        Else
            If Matriz(9, i) = "M" Then
                ItFac("Material") = Matriz(1, i)
            Else
                ItFac("Detalle") = Matriz(0, i)
            End If
        End If
        ItFac("Cantidad") = Val(Matriz(2, i))
        ItFac("Importe-Neto") = CDbl(Matriz(3, i))
        ItFac("Neto-Exento") = CDbl(Matriz(3, i))
        If Matriz(8, i) = "V" Then
            ItFac("Nro-Rem") = Val(Matriz(5, i))
        Else
            If Matriz(8, i) = "O" Then
                ItFac("IdRem_Obra") = Val(Matriz(5, i))
            End If
        End If
        ItFac("Doc") = "FA"
        ItFac("Tipo_Mat") = Matriz(9, i)
        ItFac.Update
    Next i
    'Cta. Cte. <<< ---------------------------------------------
    If Label1.Visible = True Then
        CC.AddNew
        CC("Nro-Deuda") = Trim(IntText1.Text)
    Else
        CC.Index = "Deuda+Doc"
        CC.Seek "=", IntText1.Text, "FA"
        CC.Edit
    End If
    CC("Cliente") = Combo1.Tag
    If IsDate(DateText1) Then
        CC("Fecha") = DateText1
    Else
        CC("Fecha") = Null
    End If
    CC("Debitos") = CDbl(Text15)
    CC("Importe") = CDbl(Text15)
    CC("Saldo") = CDbl(Text15)
    CC("Doc") = "FA"
    CC("Mov_Int") = IIf(Combo3.Text = "X", "S", "N")
    CC.Update
    'Marco los remitos como facturados <<< -----------------------
    Remito.Index = "Nro-Int"
    For r = 0 To filRem - 1
        Remito.Seek "=", MatRem(r)
        If Not Remito.NoMatch Then
            Remito.Edit
            Remito("Estado") = "F"
            Remito.Update
        End If
    Next r
    'y también los remitos x obra
    RemObra.Index = "IdRemito"
    For r = 0 To filRemO - 1
        RemObra.Seek "=", MatRemO(r)
        If Not RemObra.NoMatch Then
            RemObra.Edit
            RemObra("Estado") = "F"
            RemObra.Update
        End If
    Next r
    
    'DBEngine.CommitTrans
    MsgBox "Factura Nº: " & IntText1, 64
    '-------------------
    'Emitir FA >>>
    'Llamo a pantalla de Impresión
    gDeuda = Val(IntText1)
    ImpYa.Combo1.Text = Combo3.Text
    ImpYa.Combo2.Text = Combo2.Text
    ImpYa.Show 1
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
    Text17.Text = "": Text17.Enabled = False
    Text1 = ""
    Erase MatRem
    filRem = -1
    Erase MatRemO
    filRemO = -1
    Label1.Visible = False
    IntText1.Locked = False: IntText1.Text = 0
    Text2 = ""
    Text3 = ""
    Text4 = ""
    Text5 = ""
    Text6 = ""
    Text12 = ""
    Combo1.Clear
    Combo1.Text = ""
    Combo1.Tag = ""
    Combo2.Text = ""
    Combo2.Tag = ""
    Combo2.Locked = True
    Combo3.Text = ""
    Combo3.Tag = ""
    Combo3.Locked = True
    BorroFechaL DateText1
    BorroFechaL DateText2
    '-------------------------------
    Command3D1.Enabled = False
    Command3D2.Enabled = False
    Command3D3.Enabled = False
    Command3D4.Enabled = True
    Command5.Enabled = True
    '-------------------------------
    Combo4.Clear: Combo4.Text = "": Combo4.Tag = ""
    Text7 = ""
    Text8 = Format(0, "Fixed")
    Text9 = ""
    Text10 = ""
    Text11 = Format(0, "Fixed")
    Text13 = Format(0, "Fixed")
    Text14 = Format(0, "Fixed")
    Text15 = Format(0, "Fixed")
    Text16 = Format(0, "Fixed")
    Label17.Caption = ""
    Check1.Value = 0
    ApagarCampos
    Command1.Enabled = False
    Command2.Enabled = False
    Command3.Enabled = False
    Command4.Enabled = False
    mFils = -1
    mCols = 10
    Erase Matriz
    DBGrid1.Enabled = False
    DBGrid1.Refresh
    CurFrame = 1
    TabStrip1.Tabs(1).Selected = True
    Frame1(0).Visible = True
    Frame1(1).Visible = False
End Sub


Private Sub TraerRem()
    Screen.MousePointer = 11
    mCols = 10
    Set Snp = Nothing
    xCons = "Remitos Pendientes"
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
            If Snp("Articulo") <> 0 Then
                Matriz(0, i) = Snp("Identificacion")
                Matriz(1, i) = Snp("Articulo")
                If Snp("Prod_elaborado") = "N" Then
                    Matriz(9, i) = "A"
                Else
                    Matriz(9, i) = "H"
                End If
            Else
                Matriz(0, i) = Snp("Descripcion")
                Matriz(1, i) = Snp("Material")
                Matriz(9, i) = "M"
            End If
            Matriz(2, i) = Snp("Cantidad")
            Matriz(3, i) = Format(Snp("Imp-Unit"), "Fixed")
            Matriz(4, i) = Format(Snp("Imp-Total"), "Fixed")
            Matriz(5, i) = Snp("Nro-Rem")
            Matriz(6, i) = Snp("Numero")
            Matriz(7, i) = i
            Matriz(8, i) = "V"  'Rem. x vtas.
            Text8 = CDbl(Text8) + Snp("Imp-Total")
            t = CDbl(Text8) * CDbl(Text13) / 100
            Text14 = Format(t, "Fixed")
            Text15 = Format(t + CDbl(Text8), "Fixed")
            If Check1.Value = 1 Then
                t = CDbl(Text8) * CDbl(Text16) / 100
                Text11 = Format(t, "Fixed")
                Text15 = Format(CDbl(Text11) + CDbl(Text15), "Fixed")
            End If
            
            If i < Filas - 1 Then Snp.MoveNext
        Next i
        mFils = Filas
        'Agrego el Remito a la matriz
        If filRem < 0 Then filRem = 0
        filRem = filRem + 1
        ReDim Preserve MatRem(filRem)
        MatRem(filRem - 1) = Snp("Nro-Rem")
    End If
    DBGrid1.Enabled = True
    DBGrid1.Refresh
    Screen.MousePointer = 0
End Sub
Private Sub TraerDatos()
    'Command3D1.Enabled = True
    Command3D2.Enabled = True
    Command3D3.Enabled = True
    Command3D4.Enabled = False
    Command5.Enabled = False
    'Impresión
    Command4.Enabled = True
    '-------------------------------------------------------
    'Campos <<<
    IntText1 = Factura("Nro-Int")
    Text1 = Factura("Doc")
    Traigo Me, Clte, "Codigo", Factura("Cliente"), "Razon-Social", Combo1
    DatosClte
    If Factura("Importe-IIBB") <> "" Then
        If CDbl(Factura("Importe-IIBB")) > 0 Then
            Check1.Value = 1
        Else
            Check1.Value = 0
        End If
    End If
    If IsDate(Factura("Fecha")) Then DateText1 = Format(Factura("Fecha"), "dd/mm/yyyy")
    If IsDate(Factura("Fecha-Vto")) Then DateText2 = Format(Factura("Fecha-Vto"), "dd/mm/yyyy")
    If Factura("Importe-Total") <> "" Then Text8 = Format(Factura("Importe-Total"), "Fixed")
    If Factura("Porc-Iva") <> "" Then Text13 = Format(Factura("Porc-Iva"), "Fixed")
    If Factura("Importe-Iva") <> "" Then Text14 = Format(Factura("Importe-Iva"), "Fixed")
    If Factura("Porc-IIBB") <> "" Then Text16 = Format(Factura("Porc-IIBB"), "Fixed")
    If Factura("Importe-IIBB") <> "" Then Text11 = Format(Factura("Importe-IIBB"), "Fixed")
    If Factura("Importe-Neto") <> "" Then Text15 = Format(Factura("Importe-Neto"), "Fixed")
    If Factura("Letra") <> "" Then
        Combo3.Text = Factura("Letra")
        Combo3.Tag = Factura("Letra")
    End If
    'If Factura("Sucursal") <> "" Then
    '    Traigo Me, Sucur, "Codigo", Factura("Sucursal"), "Descripcion", Combo2
    '    Combo2.Text = Format(Combo2.Text, "0000")
    'End If
    'Esto lo cambié porque ahora guardo la descripción de la sucursal, no el código
    If Factura("Sucursal") <> "" Then Combo2.Text = Format(Factura("Sucursal"), "0000")
    'Si ya fue impresa...
    If Val(Factura("Nro-Fac")) > 0 Then
        '... no se puede modificar ni borrar
        Command3D1.Enabled = False
        Command3D3.Enabled = False
        If Factura("Nro-Fac") <> "" Then Text12 = Format$(Factura("Nro-Fac"), "00000000")
    End If
    Combo2.Locked = True
    Combo3.Locked = True
    '...o si tiene algún pago no la puede borrar
    CC.Index = "Deuda+Doc"
    CC.Seek "=", IntText1.Text, "FA"
    If Not CC.NoMatch Then
        If CC("Saldo") <> CC("Importe") Then Command3D3.Enabled = False
    End If
    If Text1 <> "FA" Then
        Command3D1.Enabled = False
        Command3D3.Enabled = False
    End If
End Sub

Private Sub TraerRemO()
  Screen.MousePointer = 11
    mCols = 10
    Set Snp = Nothing
    xCons = "Remitos_Obra_Pdtes"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Nro = gOC
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        If mFils < 0 Then mFils = 0
        Filas = mFils + Snp.RecordCount
        ReDim Preserve Matriz(mCols, Filas)
        For i = mFils To Filas - 1
            If Snp("Tipo_Mat") = "A" Or Snp("Tipo_mat") = "H" Then
                Matriz(0, i) = Snp("Identificacion")
                Matriz(1, i) = Snp("Articulo")
            Else
                Matriz(0, i) = Snp("Materiales.Descripcion")
                Matriz(1, i) = Snp("Material")
            End If
            Matriz(2, i) = Snp("Cantidad")
            Matriz(3, i) = Format(Snp("Imp-Unit"), "Fixed")
            Matriz(4, i) = Format(Snp("Imp-Total"), "Fixed")
            Matriz(5, i) = Snp("IdRemito")
            Matriz(6, i) = Snp("Numero")
            Matriz(7, i) = i
            Matriz(8, i) = "O"  'Rem. x obra
            Matriz(9, i) = Snp("Tipo_Mat")
            
            Text8 = CDbl(Text8) + Snp("Imp-Total")
            t = CDbl(Text8) * CDbl(Text13) / 100
            Text14 = Format(t, "Fixed")
            Text15 = Format(t + CDbl(Text8), "Fixed")
            If Check1.Value = 1 Then
                t = CDbl(Text8) * CDbl(Text16) / 100
                Text11 = Format(t, "Fixed")
                Text15 = Format(CDbl(Text11) + CDbl(Text15), "Fixed")
            End If
            
            If i < Filas - 1 Then Snp.MoveNext
        Next i
        mFils = Filas
        'Agrego el Remito a la matriz
        If filRemO < 0 Then filRemO = 0
        filRemO = filRemO + 1
        ReDim Preserve MatRemO(filRemO)
        MatRemO(filRemO - 1) = Snp("IdRemito")
    End If
    DBGrid1.Enabled = True
    DBGrid1.Refresh
    Screen.MousePointer = 0
End Sub

Private Sub ValidarDatos()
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
Private Sub ValidarItem()
    If Combo4.Text <> "" Then
        Valido Me, Artic, "Identificacion", Combo4.Text, "Codigo", Combo4
        If EncontroVal = 1 Then
            Combo4.Text = ""
            Combo4.Tag = ""
            Combo4.SetFocus
            Exit Sub
        Else
            Text10 = ""
        End If
    Else
        Combo4.Tag = ""
    End If
    If Combo4.Tag = "" And Text10 = "" Then
        EncontroVal = 1
        Text10.SetFocus
        Exit Sub
    End If
    If IsNumeric(Text7) Then
        If Val(Text7) < 0 Then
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
    Factura.Index = "Nro-Int"
    Factura.Seek "=", IntText1
    If Not Factura.NoMatch Then
'        If Factura("Estado") <> "P" Then
'            EncontroVal = 1
'            MsgBox "La orden tiene artículos entregados. No puede borrarse", vbCritical
'            Exit Sub
'        End If
    End If
End Sub

Private Sub Check1_Click()
    If Check1.Value = 0 Then
        Text16 = Format(0, "Fixed")
    Else
        Text16 = Format(2, "Fixed")
    End If
End Sub

Private Sub Combo1_GotFocus()
    Foco Combo1
End Sub


Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo1, "Clientes", "Razon-Social", "Codigo", 2, "", Clte
        If Combo1.Tag <> "" Then
            DatosClte
            TabStrip1.Tabs(2).Selected = True
            If Check1.Value = 0 Then
                Text16 = Format(0, "Fixed")
            Else
                Text16 = Format(2, "Fixed")
            End If
        End If
    End If
End Sub




Private Sub Combo2_GotFocus()
    Foco Combo2
End Sub


Private Sub Combo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo2, "Sucursales", "DESCRIPCION", "CODIGO", 2, "", Sucur
        If Combo2.Tag <> "" Then Combo1.SetFocus
    End If
End Sub


Private Sub Combo3_GotFocus()
    Foco Combo3
End Sub


Private Sub Combo3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Combo3.Text <> "" Then
            If Combo3.Text = "A" Or Combo3.Text = "B" Or Combo3.Text = "X" Then
                Combo3.Tag = Combo3.Text
                If Combo3.Text = "A" Then
                    Set PIva = DB.OpenRecordset("Select ValorDbl from Parametros where IdParametro = 1")
                    If PIva.RecordCount > 0 Then
                        Text13 = Format(PIva("ValorDbl"), "Fixed")
                    Else
                        Text13 = Format(0, "Fixed")
                    End If
                    Set PIva = Nothing
                Else
                    Text13 = Format(0, "Fixed")
                End If
                Combo2.SetFocus
            Else
                Combo3.Text = ""
                Combo3.Tag = ""
            End If
        End If
    End If
End Sub


Private Sub Combo4_GotFocus()
    Foco Combo4
End Sub


Private Sub Combo4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text10 = "" Then
            BCombo Me, Combo4, "Articulos", "IDENTIFICACION", "CODIGO", 2, "", Artic
            If Combo4.Tag <> "" Then Text7.SetFocus
        Else
            Combo4.Text = ""
            Combo4.Tag = ""
            Text7.SetFocus
        End If
    End If
End Sub


Private Sub Command1_Click()
    gOC = 0
    RemPdtes.Text1.Text = Combo1.Text
    RemPdtes.Text1.Tag = Combo1.Tag
    RemPdtes.Show 1
    If gOC > 0 Then
        EncontroVal = 0
        If filRem > 0 Then ChequearRem
        If EncontroVal = 0 Then TraerRem
    End If
End Sub

Private Sub Command2_Click()
    op = "A"
    PrenderCampos
    ApagarBotones
    Label17.Caption = "Agregando ..."
    Text10.SetFocus
End Sub

Private Sub Command3_Click()
    op = "B"
    Label17.Caption = "Eliminando ..."
    Text17.Enabled = True
    Text17.Text = ""
    Text17.SetFocus
    
    
    
    If DBGrid1.Row >= 0 Then
        res = MsgBox("¿Confirma el borrado del ítem " & DBGrid1.Columns(0).Value & " ?", 36)
        If res = 6 Then
            Text8 = Format(CDbl(Text8) - CDbl(DBGrid1.Columns(4).Value), "Fixed")
            t = CDbl(Text8) * CDbl(Text13) / 100
            Text14 = Format(t, "Fixed")
            Text15 = Format(t + CDbl(Text8), "Fixed")
            
            'IIBB
            If Check1.Value = 1 Then
                t = CDbl(Text8) * CDbl(Text16) / 100
                Text11 = Format(t, "Fixed")
                Text15 = Format(t + CDbl(Text15), "Fixed")
            End If
            
            BorroFilaM DBGrid1, ByVal Fila, Matriz, mFils, mCols
            Renumerar
            DBGrid1.Refresh
        End If
        Command3.Enabled = False
        If Command1.Enabled = True Then Command1.SetFocus
    End If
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
        MsgBox "No tiene autorización para dar de Baja", vbCritical
        Exit Sub
    End If
    
    EncontroVal = 0
    Verificar
    If EncontroVal = 0 Then
        res = MsgBox("¿ Confirma borrar la Factura ?", 36)
        If res = 6 Then
            On Error GoTo ErrorHandlerB
            DBEngine.BeginTrans
            'Borro Cabecera, Items y Cta.Cte.
            DB.Execute "Delete * from [FACTURAS] where [NRO-INT] = " & IntText1
            DB.Execute "Delete * from [FACTURAS ITEMS] where [NRO-INT] = " & IntText1
            DB.Execute "Delete * from [CTA CTE] where [NRO-DEUDA] = " & IntText1
            'Desmarco Remitos
            Remito.Index = "Nro-Int"
            For r = 0 To filRem - 1
                Remito.Seek "=", MatRem(r)
                If Not Remito.NoMatch Then
                    Remito.Edit
                    Remito("Estado") = "P"
                    Remito.Update
                End If
            Next r
            'y remitos x obra
            RemObra.Index = "IdRemito"
            For r = 0 To filRemO - 1
                RemObra.Seek "=", MatRemO(r)
                If Not RemObra.NoMatch Then
                    RemObra.Edit
                    RemObra("Estado") = "P"
                    RemObra.Update
                End If
            Next r
           
            DBEngine.CommitTrans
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
    BusqFac.Show 1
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
    
    If Val(Text12) > 0 Then
  '      r = MsgBox("Factura ya impresa. ¿Continúa?", vbYesNo)
   '     If r <> 6 Then Exit Sub
        MsgBox "La factura ya fue impresa. Debe anular para reimprimir", vbInformation
        Exit Sub
    End If
    gDeuda = Val(IntText1)
    ImpYa.Combo1.Text = Combo3.Text
    ImpYa.Combo2.Text = Combo2.Text
    ImpYa.Show 1
    Command3D2_Click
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
    op = "M"
    Label17.Caption = "Modificando ..."
    Text17.Enabled = True
    Text17.Text = ""
    Text17.SetFocus
End Sub

Private Sub Command7_Click()
    gOC = 0
    RemOPdtes.Text1.Text = Combo1.Text
    RemOPdtes.Text1.Tag = Combo1.Tag
    RemOPdtes.Show 1
    If gOC > 0 Then
        EncontroVal = 0
        If filRemO > 0 Then ChequearRemO
        If EncontroVal = 0 Then TraerRemO
    End If
End Sub

Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText1 <> "" Then
            If IsDate(DateText1) Then
                DateText2.SetFocus
            Else
                BorroFechaL DateText1
            End If
        End If
    End If
End Sub


Private Sub DateText2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText2 <> "" Then
            If IsDate(DateText2) Then
                If DateValue(DateText2) < DateValue(DateText1) Then
                    BorroFechaL DateText2
                Else
                    If Val(IntText1) = 0 Then
                        Combo3.SetFocus
                    Else
                        Combo1.SetFocus
                    End If
                End If
            Else
                BorroFechaL DateText2
            End If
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
    Set TIva = DB.OpenRecordset("Iva")
    Set Artic = DB.OpenRecordset("Articulos")
    Set Factura = DB.OpenRecordset("Facturas")
    Set ItFac = DB.OpenRecordset("Facturas Items")
    Set Contador = DB.OpenRecordset("Contador Facturas")
    Set CC = DB.OpenRecordset("Cta Cte")
    Set Remito = DB.OpenRecordset("Remitos")
    Set RemObra = DB.OpenRecordset("Remitos_Obras")
    Set Sucur = DB.OpenRecordset("Sucursales")
    Limpiar
    Combo3.AddItem "A": Combo3.AddItem "B": Combo3.AddItem "X"
    Lleno Sucur, Combo2, "Descripcion"
    
    Permiso = qPermisos(ByVal gbNivel, "FAC03")
End Sub
Private Sub Renumerar()
    For i = 0 To mFils - 1
        Matriz(7, i) = i
    Next i
End Sub


Private Sub ApagarBotones()
    Command1.Enabled = False
    Command2.Enabled = False
    Command3.Enabled = False
    Command6.Enabled = False
End Sub


Private Sub PrenderCampos()
    Text7.Enabled = True
    Text9.Enabled = True
    Text10.Enabled = True
    Combo4.Enabled = True
End Sub


Private Sub ApagarCampos()
    Text7.Enabled = False
    Text9.Enabled = False
    Text10.Enabled = False
    Combo4.Enabled = False
End Sub


Sub LlenarGrid()
    Screen.MousePointer = 11
    mCols = 10
    mFils = -1
    Erase Matriz
    Erase MatRem
    filRem = 0
    Erase MatRemO
    filRemO = 0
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
        filRemO = 1
        ReDim MatRemO(filRemO)
        MatRemO(filRemO - 1) = Snp("IdRem_Obra")
        RemOAnt = Snp("IdRem_Obra")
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
            If Snp("IdRem_Obra") <> RemOAnt And Snp("IdRem_Obra") > 0 Then
                filRemO = filRemO + 1
                ReDim Preserve MatRemO(filRemO)
                MatRemO(filRemO - 1) = Snp("IdRem_Obra")
                RemOAnt = Snp("IdRem_Obra")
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
            Matriz(7, i) = i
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
    Erase MatRemO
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
                Text1 = "FA"
                IntText1.Text = 0
                IntText1.Locked = True
                Combo2.Locked = False
                Combo3.Locked = False
                Alta
                Command4.Enabled = False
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
    Command6.Enabled = True
End Sub


Private Sub Text10_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text10 <> "" Then
            Text7.SetFocus
        Else
            Combo4.SetFocus
        End If
    End If
End Sub


Private Sub Text13_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Not IsNumeric(Text13) Then
            Text13 = 0
        Else
            If CDbl(Text13.Text) > 100 Then
                Text13 = ADecimal(gbSepDec, 0)
            Else
                Text13 = ADecimal(gbSepDec, Text13.Text)
                t = CDbl(Text8.Text) * CDbl(Text13.Text) / 100
                Text14 = ADecimal(gbSepDec, t)
                Text15 = ADecimal(gbSepDec, CDbl(Text8.Text) + CDbl(Text11.Text) + CDbl(Text14.Text))
                If Command3D1.Enabled = True Then Command3D1.SetFocus
            End If
        End If
    End If
End Sub


Private Sub Text16_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Not IsNumeric(Text16) Then
            Text16 = 0
        Else
            If CDbl(Text16) > 100 Then
                Text16 = ADecimal(gbSepDec, 0)
            Else
                Text16 = ADecimal(gbSepDec, Text16.Text)
                t = CDbl(Text8.Text) * CDbl(Text16.Text) / 100
                Text11 = ADecimal(gbSepDec, t)
                Text15 = ADecimal(gbSepDec, CDbl(Text8.Text) + CDbl(Text11.Text) + CDbl(Text14.Text))
                If Command3D1.Enabled = True Then Command3D1.SetFocus
            End If
        End If
    End If
End Sub


Private Sub Text17_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text17.Text = "" Then Exit Sub
        If Not IsNumeric(Text17.Text) Then
            Text17.Text = ""
            Exit Sub
        End If
        If Val(Text17.Text) <= 0 Then
            Text17.Text = ""
            Exit Sub
        End If
        If Val(Text17.Text) > mFils Then
            Text17.Text = ""
            Exit Sub
        End If
        
        Fila = Val(Text17.Text) - 1
               
        If op = "B" Or op = "M" Then
            'Lo puede eliminar o modificar sólo si fue agregado, no si viene de un Remito
            If Val(Matriz(5, Fila)) <> 0 Then
                MsgBox "No se puede eliminar o cambiar un artículo traído de un Remito", vbCritical
                Text17 = ""
                Exit Sub
            End If
            Text8 = Format(CDbl(Text8) - CDbl(Matriz(4, Fila)), "###,##0.000")
        End If
                
        If Matriz(1, Fila) = 0 Then
            Text10.Text = Matriz(0, Fila)
            Combo4.Text = ""
            Combo4.Tag = ""
        Else
            Combo4.Text = Matriz(0, Fila)
            Combo4.Tag = Matriz(1, Fila)
            Text10.Text = ""
        End If
        Text7.Text = Matriz(2, Fila)
        Text9.Text = Matriz(3, Fila)
                
        If op = "B" Then
            res = MsgBox("¿Confirma el borrado del artículo " & Matriz(0, Fila) & " ?", 36)
            If res = 6 Then
               
                BorroFilaM DBGrid1, ByVal Fila, Matriz, mFils, mCols
                Renumerar
                
                DBGrid1.Refresh
            Else
                'le agrego de nuevo lo que le habia restado
                Text8 = Format(CDbl(Text8) + CDbl(Matriz(4, Fila)), "###,##0.000")
            End If
            Text17.Text = "": Text17.Enabled = False
            op = ""
            Fila = -1
            
            Combo4.Text = "": Combo4.Tag = ""
            Text7.Text = ""
            Text9.Text = ""
            
            Text17 = ""
            
            If Command2.Enabled = True Then Command2.SetFocus
        Else
            PrenderCampos
            Combo4.SetFocus
        End If
    End If
End Sub


Private Sub Text7_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text7) Then
            If Val(Text7) >= 0 Then
                Text9.SetFocus
            End If
        Else
            Text7 = ""
        End If
    End If
End Sub


Private Sub Text9_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text9.Text) Then
            Text9.Text = ADecimal(gbSepDec, Text9.Text)
            If CDbl(Text9.Text) >= 0 Then
                EncontroVal = 0
                ValidarItem
                If EncontroVal = 0 Then
                    AgregarItem
                    Combo4.Text = ""
                    Combo4.Tag = ""
                    Combo4.Clear
                    Text10 = ""
                    Text7 = ""
                    Text9 = ""
                    If Command1.Enabled = True Then Command1.SetFocus
                End If
            End If
        Else
            Text9 = ADecimal(gbSepDec, 0)
        End If
    End If
End Sub


