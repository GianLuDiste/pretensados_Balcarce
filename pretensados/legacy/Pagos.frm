VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form Pagos 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Orden de Pago"
   ClientHeight    =   7200
   ClientLeft      =   30
   ClientTop       =   330
   ClientWidth     =   10995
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
   HelpContextID   =   3500
   Icon            =   "Pagos.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7200
   ScaleWidth      =   10995
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Caption         =   "   Seleccionar comprobante ...   "
      ForeColor       =   &H00008000&
      Height          =   3855
      Index           =   1
      Left            =   480
      TabIndex        =   50
      Top             =   3120
      Width           =   9975
      Begin VB.CommandButton Command2 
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
         Left            =   8760
         Picture         =   "Pagos.frx":57E2
         Style           =   1  'Graphical
         TabIndex        =   70
         Top             =   240
         Width           =   975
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
         Height          =   315
         Left            =   960
         Locked          =   -1  'True
         Sorted          =   -1  'True
         TabIndex        =   53
         Text            =   "Combo1"
         Top             =   360
         Width           =   5055
      End
      Begin VB.TextBox Text7 
         Alignment       =   1  'Right Justify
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
         Height          =   285
         Left            =   7320
         Locked          =   -1  'True
         TabIndex        =   52
         Text            =   "0.00"
         Top             =   360
         Width           =   1305
      End
      Begin VB.TextBox Text6 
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
         Left            =   6480
         TabIndex        =   51
         Text            =   "0"
         Top             =   360
         Width           =   495
      End
      Begin MSDBGrid.DBGrid DBGrid4 
         Height          =   2415
         Left            =   240
         OleObjectBlob   =   "Pagos.frx":5D6C
         TabIndex        =   54
         TabStop         =   0   'False
         Top             =   1200
         Width           =   9525
      End
      Begin VB.Label Label15 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Cartera"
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
         Left            =   360
         TabIndex        =   58
         Top             =   360
         Width           =   510
      End
      Begin VB.Label Label13 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "$"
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
         Left            =   7080
         TabIndex        =   57
         Top             =   360
         Width           =   90
      End
      Begin VB.Label Label11 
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
         Left            =   6240
         TabIndex        =   56
         Top             =   360
         Width           =   105
      End
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "COMPROBANTES PENDIENTES"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   240
         TabIndex        =   55
         Top             =   960
         Width           =   9525
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "  Retenciones  "
      Height          =   1575
      Index           =   0
      Left            =   1920
      TabIndex        =   63
      Top             =   3240
      Width           =   2895
      Begin VB.TextBox Text15 
         Alignment       =   1  'Right Justify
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
         Height          =   285
         Left            =   1080
         TabIndex        =   66
         Text            =   "0.00"
         ToolTipText     =   "Importe retención"
         Top             =   1080
         Width           =   1515
      End
      Begin VB.TextBox Text14 
         Alignment       =   1  'Right Justify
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
         Height          =   285
         Left            =   1080
         TabIndex        =   65
         Text            =   "0.00"
         ToolTipText     =   "Importe retención"
         Top             =   720
         Width           =   1515
      End
      Begin VB.TextBox Text13 
         Alignment       =   1  'Right Justify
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
         Height          =   285
         Left            =   1080
         TabIndex        =   64
         Text            =   "0.00"
         ToolTipText     =   "Importe retención"
         Top             =   360
         Width           =   1515
      End
      Begin VB.Label Label18 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "I.V.A."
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
         TabIndex        =   69
         Top             =   1080
         Width           =   390
      End
      Begin VB.Label Label17 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Ganancias"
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
         TabIndex        =   68
         Top             =   720
         Width           =   765
      End
      Begin VB.Label Label16 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Ing. Brutos"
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
         TabIndex        =   67
         Top             =   360
         Width           =   765
      End
   End
   Begin VB.Frame Frame3D2 
      Height          =   3135
      Left            =   120
      TabIndex        =   27
      Top             =   3960
      Width           =   10770
      Begin VB.Frame Frame1 
         Height          =   1095
         Left            =   9480
         TabIndex        =   43
         Top             =   480
         Visible         =   0   'False
         Width           =   1215
         Begin VB.TextBox Text12 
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
            TabIndex        =   44
            Text            =   "0"
            Top             =   480
            Width           =   375
         End
         Begin VB.Label Label1 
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
            TabIndex        =   45
            Top             =   480
            Width           =   105
         End
      End
      Begin VB.CommandButton Command3D1 
         Appearance      =   0  'Flat
         Caption         =   "&Registrar Pago"
         Height          =   1095
         Left            =   9480
         Picture         =   "Pagos.frx":72B7
         Style           =   1  'Graphical
         TabIndex        =   71
         Top             =   480
         Width           =   1215
      End
      Begin VB.TextBox Text8 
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
         Left            =   9600
         TabIndex        =   59
         Text            =   "0"
         Top             =   480
         Visible         =   0   'False
         Width           =   495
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
         Left            =   1200
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   19
         Text            =   "Text3"
         Top             =   2640
         Width           =   1335
      End
      Begin VB.CommandButton AgrBut2 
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
         Height          =   495
         Left            =   8640
         Picture         =   "Pagos.frx":DB09
         Style           =   1  'Graphical
         TabIndex        =   12
         ToolTipText     =   "Agregar"
         Top             =   480
         Width           =   735
      End
      Begin VB.CommandButton BorBut2 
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
         Height          =   495
         Left            =   8640
         Picture         =   "Pagos.frx":E093
         Style           =   1  'Graphical
         TabIndex        =   13
         ToolTipText     =   "Borrar"
         Top             =   1080
         Width           =   735
      End
      Begin VB.TextBox Text9 
         Alignment       =   1  'Right Justify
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
         Left            =   9120
         TabIndex        =   21
         Text            =   "0.00"
         Top             =   2040
         Width           =   1455
      End
      Begin VB.TextBox Text11 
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
         Left            =   4920
         MaxLength       =   18
         TabIndex        =   17
         Text            =   "Text11"
         Top             =   2040
         Width           =   2895
      End
      Begin VB.TextBox Text10 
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
         Left            =   3360
         TabIndex        =   16
         Text            =   "0"
         Top             =   2040
         Width           =   1455
      End
      Begin VB.ComboBox Combo6 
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
         Left            =   120
         Sorted          =   -1  'True
         TabIndex        =   15
         Text            =   "Combo6"
         Top             =   2040
         Width           =   3135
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
         Left            =   3360
         MaxLength       =   100
         TabIndex        =   20
         Text            =   "Text1"
         Top             =   2640
         Width           =   4455
      End
      Begin VB.TextBox FloatText1 
         Alignment       =   1  'Right Justify
         ForeColor       =   &H000000C0&
         Height          =   285
         Left            =   9120
         Locked          =   -1  'True
         TabIndex        =   14
         TabStop         =   0   'False
         Text            =   "0.00"
         Top             =   2640
         Width           =   1455
      End
      Begin MSDBGrid.DBGrid DBGrid2 
         Height          =   1215
         Left            =   120
         OleObjectBlob   =   "Pagos.frx":E61D
         TabIndex        =   22
         Top             =   480
         Width           =   8415
      End
      Begin MSMask.MaskEdBox DateText2 
         Height          =   300
         Left            =   7920
         TabIndex        =   18
         Top             =   2040
         Width           =   1005
         _ExtentX        =   1773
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
         Format          =   "DD/MM/YYYY"
         Mask            =   "99/99/9999"
         PromptChar      =   "_"
      End
      Begin VB.Label Label5 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nro. Orden"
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
         TabIndex        =   47
         Top             =   2640
         Width           =   780
      End
      Begin VB.Label Label8 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Total Valores"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   8040
         TabIndex        =   46
         Top             =   2640
         Width           =   930
      End
      Begin VB.Line Line2 
         BorderColor     =   &H00FFFFFF&
         X1              =   120
         X2              =   10560
         Y1              =   2505
         Y2              =   2505
      End
      Begin VB.Label Label19 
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
         Left            =   9120
         TabIndex        =   42
         Top             =   1800
         Width           =   660
      End
      Begin VB.Label Label24 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fec. Vto."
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
         Left            =   7920
         TabIndex        =   41
         Top             =   1800
         Width           =   645
      End
      Begin VB.Label Label32 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Detalle Banco"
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
         Left            =   4920
         TabIndex        =   40
         Top             =   1800
         Width           =   1020
      End
      Begin VB.Label Label33 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Comprobante"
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
         Left            =   3360
         TabIndex        =   39
         Top             =   1800
         Width           =   945
      End
      Begin VB.Label Label34 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Cartera"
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
         Left            =   120
         TabIndex        =   38
         Top             =   1800
         Width           =   510
      End
      Begin VB.Label Label12 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "VALORES EMITIDOS"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   37
         Top             =   240
         Width           =   8415
      End
      Begin VB.Label Label7 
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
         Left            =   2640
         TabIndex        =   25
         Top             =   2640
         Width           =   495
      End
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
      Height          =   495
      Left            =   10200
      Picture         =   "Pagos.frx":FD08
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Buscar"
      Top             =   50
      Width           =   615
   End
   Begin VB.CommandButton Command3D2 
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
      Height          =   495
      Left            =   9480
      Picture         =   "Pagos.frx":1070A
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Cancelar las modificaciones"
      Top             =   50
      Width           =   690
   End
   Begin VB.ComboBox Combo12 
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
      Left            =   4560
      Sorted          =   -1  'True
      TabIndex        =   2
      Text            =   "Combo12"
      Top             =   120
      Width           =   4815
   End
   Begin VB.CheckBox Check3 
      Caption         =   "Movimiento Interno"
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   7560
      TabIndex        =   60
      Top             =   0
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.Frame Frame3D1 
      Height          =   3375
      Left            =   120
      TabIndex        =   26
      Top             =   600
      Visible         =   0   'False
      Width           =   10770
      Begin VB.TextBox Text16 
         Alignment       =   1  'Right Justify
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
         Height          =   285
         Left            =   120
         Locked          =   -1  'True
         TabIndex        =   61
         Text            =   "0.00"
         ToolTipText     =   "Importe retención"
         Top             =   2880
         Width           =   1635
      End
      Begin VB.CommandButton Command3D5 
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
         Height          =   495
         Left            =   4560
         Picture         =   "Pagos.frx":10A14
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "OK"
         Top             =   1200
         Width           =   735
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
         ForeColor       =   &H00008000&
         Height          =   285
         Left            =   4200
         Locked          =   -1  'True
         TabIndex        =   48
         TabStop         =   0   'False
         Text            =   "0.00"
         Top             =   2040
         Width           =   1290
      End
      Begin VB.CommandButton BorBut 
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
         Height          =   495
         Left            =   4560
         Picture         =   "Pagos.frx":10F9E
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "Borrar"
         Top             =   720
         Width           =   735
      End
      Begin VB.CommandButton AgrBut 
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
         Height          =   495
         Left            =   4560
         Picture         =   "Pagos.frx":11528
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Agregar"
         Top             =   240
         Width           =   735
      End
      Begin VB.TextBox Text5 
         Alignment       =   1  'Right Justify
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
         Height          =   285
         Left            =   2400
         TabIndex        =   9
         Text            =   "0.00"
         Top             =   2040
         Width           =   1545
      End
      Begin VB.TextBox Text4 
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
         Left            =   720
         TabIndex        =   8
         Text            =   "0"
         Top             =   2040
         Width           =   495
      End
      Begin VB.TextBox FloatText4 
         Alignment       =   1  'Right Justify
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
         Height          =   285
         Left            =   1800
         TabIndex        =   10
         Text            =   "0.00"
         Top             =   2880
         Width           =   1635
      End
      Begin VB.TextBox FloatText2 
         Alignment       =   1  'Right Justify
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   3840
         Locked          =   -1  'True
         TabIndex        =   11
         TabStop         =   0   'False
         Text            =   "0.00"
         Top             =   2880
         Width           =   1650
      End
      Begin MSDBGrid.DBGrid DBGrid3 
         Height          =   1335
         Left            =   120
         OleObjectBlob   =   "Pagos.frx":11AB2
         TabIndex        =   32
         Top             =   480
         Width           =   4245
      End
      Begin MSDBGrid.DBGrid DBGrid1 
         Height          =   2655
         Left            =   5520
         OleObjectBlob   =   "Pagos.frx":12B15
         TabIndex        =   35
         TabStop         =   0   'False
         Top             =   480
         Width           =   5085
      End
      Begin VB.Label Label20 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Retenciones"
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
         Left            =   120
         TabIndex        =   62
         Top             =   2640
         Width           =   900
      End
      Begin VB.Label Label9 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Total Pdte. $"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   195
         Left            =   4395
         TabIndex        =   49
         Top             =   1800
         Width           =   915
      End
      Begin VB.Label Label29 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "COMPROBANTES PENDIENTES"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   5520
         TabIndex        =   36
         Top             =   240
         Width           =   5085
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00FFFFFF&
         X1              =   120
         X2              =   5520
         Y1              =   2520
         Y2              =   2520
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
         Left            =   1680
         TabIndex        =   34
         Top             =   2040
         Width           =   660
      End
      Begin VB.Label Label3 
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
         Left            =   480
         TabIndex        =   33
         Top             =   2040
         Width           =   105
      End
      Begin VB.Label Label30 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "DEUDAS CANCELADAS"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   31
         Top             =   240
         Width           =   4245
      End
      Begin VB.Label Label26 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Neto Pagado"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   4200
         TabIndex        =   29
         Top             =   2640
         Width           =   945
      End
      Begin VB.Label Label25 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Pagado A cuenta"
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
         Left            =   1800
         TabIndex        =   28
         Top             =   2640
         Width           =   1245
      End
   End
   Begin VB.TextBox IntText1 
      Alignment       =   1  'Right Justify
      ForeColor       =   &H000000FF&
      Height          =   285
      Left            =   840
      TabIndex        =   0
      Text            =   "0"
      Top             =   120
      Width           =   975
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   2520
      TabIndex        =   1
      Top             =   120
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
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Proveedor"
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
      Left            =   3720
      TabIndex        =   30
      Top             =   150
      Width           =   735
   End
   Begin VB.Label Label2 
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
      Left            =   1920
      TabIndex        =   24
      Top             =   150
      Width           =   450
   End
   Begin VB.Label Label31 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Pago Nº"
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
      Left            =   120
      TabIndex        =   23
      Top             =   150
      Width           =   600
   End
End
Attribute VB_Name = "Pagos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Prov As Recordset
Dim qCC As QueryDef
Dim CtaCte As Recordset
Dim ContP As Recordset
Dim ContF As Recordset
Dim Factu As Recordset
Dim ItMov As Recordset
Dim qMov As QueryDef
Dim Mov As Recordset
Dim Cart As Recordset
Dim Cta As Recordset
Dim Qry As QueryDef
Dim Snp As Recordset
Dim QryVal As QueryDef
Dim SnpVal As Recordset

Dim op As String    'Operación = B:Borra / A:Agrega
Dim mFils3 As Long
Dim mCols3 As Long
Dim Matriz3()
Dim mFils4 As Long
Dim mCols4 As Long
Dim Matriz4()

Dim puede1 As String
Dim puede2 As String
Dim borra1 As String
Dim borra2 As String
Dim Alta As Integer
Dim ContAC As Long
Dim Antes As Double

Dim Permiso As String
Private Sub Borrar()
    'Actualizo CTA CTE de cada comprobante
    CtaCte.Index = "Deuda+Doc"
    For k = 0 To mFils3 - 1
        If CDbl(Matriz3(5, k)) <> 0 Then
            Nro = Matriz3(1, k)
            Doc = Matriz3(2, k)
            'Busco Comprobante
            CtaCte.Seek "=", Nro, Doc
            If Not CtaCte.NoMatch Then
                'Actualizo saldo
                CtaCte.Edit
                Sdo = CtaCte("Saldo")
                Sdo = Sdo + CDbl(Matriz3(5, k))
                CtaCte("Saldo") = Sdo
                CtaCte.Update
            End If
        End If
    Next k
    
    '-------   06/01/11    -------------------------------------
    'Actualizo saldo si el pago fue hecho con valores recibidos,
    'para que el cheque vuelva a estar en cartera
    For i = 0 To mFils2 - 1
        Cart.Index = "Codigo"
        Cart.Seek "=", Matriz2(2, i)
        If Not Cart.NoMatch Then
            Cl = Cart("Clase")
            Ba = Cart("Banco")
        End If
        If Cl = "V" Or Cl = "D" Then
            ItMov.Index = "Tipo+NInt"
            ItMov.Seek "=", "COBR", Trim(Matriz2(9, i))
            If Not ItMov.NoMatch Then
                ItMov.Edit
                ItMov("Saldo") = ItMov("Debitos")
                ItMov.Update
            End If
        End If
    Next i
    
    '-----------------------------------------------------------
    
    'Borrar Recibos
    DB.Execute "Delete from [CTA CTE PRV] where DOC = 'RE' and [NRO-PAGO] = " & IntText1
    'Borrar ACP y NC
    If borra1 = "SI" Then
        DB.Execute "Delete * from [CTA CTE PRV] where [NRO-DEUDA] = " & Mov("Nro-a-Cta") & " and DOC = 'ACP'"
    End If
    If borra2 = "SI" Then
        DB.Execute "Delete * from [CTA CTE PRV] where [NRO-DEUDA] = " & Mov("Nro-NC") & " and DOC = 'NC'"
    End If
    'Borrar Movimientos
    DB.Execute "Delete * from MOVIMIENTOS where TIPO = 'PAGO' and NUMERO = " & IntText1
    DB.Execute "Delete * from [MOVIMIENTOS ITEMS] where TIPO = 'PAGO' and NUMERO = " & IntText1
End Sub

Private Sub LimpioIt()
    Text4 = ""
    Text5 = ""
    Text4.Enabled = False
    Text5.Enabled = False
    AgrBut.Enabled = True
    BorBut.Enabled = True
    op = ""
End Sub

Private Sub LimpioIt2()
    EsV = False
    Text6 = ""
    Text7 = ""
    Text7.Enabled = False
    Combo1.Text = ""
    Combo1.Tag = ""
    Frame2(1).Visible = False
End Sub


Private Sub LimpioVal()
    Combo6.Text = "": Combo6.Tag = ""
    Text10 = ""
    Text11 = ""
    BorroFechaL DateText2
    Text8 = ""
    Text9 = ADecimal(gbSepDec, 0)
    Combo6.Enabled = False
    Text10.Enabled = False
    Text11.Enabled = False
    DateText2.Enabled = False
    Text9.Enabled = False
    AgrBut2.Enabled = True
    BorBut2.Enabled = True
End Sub


Private Sub LlenoGrid4()
    mFils4 = -1
    mCols4 = 9
    Erase Matriz4
    Set Snp = Nothing
    xCons = "Valores a depositar"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Car = Combo1.Tag
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils4 = Snp.RecordCount
        ReDim Matriz4(mCols4, mFils4)
        For F = 0 To mFils4 - 1
            Matriz4(0, F) = F + 1
            Matriz4(1, F) = Format(Snp("Comprobante"), "00000000")
            Matriz4(2, F) = Snp("Fecha-Vto")
            Matriz4(3, F) = Snp("Det-Banco")
            Matriz4(4, F) = Snp("Descripcion")
            Matriz4(5, F) = Snp("Banco")
            'Matriz4(6, F) = Snp("Cta-Contable")
            Matriz4(7, F) = ADecimal(gbSepDec, Snp("Debitos"))
            Matriz4(8, F) = Snp("Nro-Int")
            If F <> mFils4 - 1 Then Snp.MoveNext
        Next F
    End If
    DBGrid4.Refresh
End Sub

Private Sub Renumero2()
    For i = 0 To mFils2 - 1
        Matriz2(0, i) = i + 1
    Next i
End Sub

Private Sub TraigoxNro(Nro)
    Mov.Index = "Nro-OP"
    Mov.Seek "=", Nro
    If Mov.NoMatch Then
        MsgBox "No existe la Orden Nº " & Nro, vbCritical
    Else
        If Mov("Tipo") = "OPD" Then
            MsgBox "La OP Nº " & Nro & " es una orden de pago directa", vbCritical
        Else
            IntText1 = Mov("Numero")
            IntText1_KeyPress (13)
        End If
    End If
End Sub

Private Sub ValidoVal()
    Valido Me, Cart, "Descripcion", Combo6.Text, "Codigo", Combo6
    If EncontroVal = 1 Then
        Combo6.Text = ""
        Combo6.Tag = ""
        Combo6.SetFocus
        Exit Sub
    End If
    If DateText2 <> "__/__/____" Then
        If Not IsDate(DateText2) Then
            EncontroVal = 1
            BorroFechaL DateText2
            DateText2.SetFocus
            Exit Sub
        End If
    End If
End Sub

Private Sub AgrBut_Click()
    op = "A"
    Text4.Enabled = True
    Text4.SetFocus
End Sub

Private Sub AgrBut2_Click()
    Combo6.Enabled = True
    Text10.Enabled = True
    Text11.Enabled = True
    DateText2.Enabled = True
    Text9.Enabled = True
    DateText2 = DateText1
    Combo6.SetFocus
End Sub

Private Sub BorBut_Click()
    op = "B"
    Text4.Enabled = True
    Text4.SetFocus
End Sub


Private Sub BorBut2_Click()
    Text12 = ""
    Frame1.Visible = True
    Text12.SetFocus
End Sub



Private Sub Combo1_GotFocus()
    Foco Combo1
End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Fil = "CLASE = 'V' or CLASE = 'D' or CLASE = 'E'"
        BCombo Me, Combo1, "Carteras", "Descripcion", "Codigo", 2, Format$(Fil), Cart
        If Combo1.Tag <> "" Then
            LlenoGrid4
            Text6.SetFocus
        End If
    End If
End Sub


Private Sub Combo12_GotFocus()
    Foco Combo12
End Sub

Private Sub Combo12_KeyPress(KeyAscii As Integer)
    If Alta Then
        If KeyAscii = 13 Then
            BCombo Me, Combo12, "Proveedores", "Razon-Social", "Codigo", 2, "", Prov
            If Combo12.Tag <> "" Then
                If Prov("Mov_Int") = "S" Then
                    Check3.Value = 1
                Else
                    Check3.Value = 0
                End If
                TraigoPdtes
                mFils2 = -1
                Erase Matriz2
                DBGrid2.Refresh
                mFils3 = -1
                Erase Matriz3
                DBGrid3.Refresh
                AgrBut.Enabled = True
                BorBut.Enabled = True
                If mFils1 > 0 Then
                    AgrBut.SetFocus
                Else
                    Command3D2.SetFocus
                End If
            End If
        End If
    Else
        KeyAscii = 0
    End If
End Sub











Private Sub Combo6_GotFocus()
    Foco Combo6
End Sub


Private Sub Combo6_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Fil = "CLASE <> 'XC' and CLASE <> 'XP' and CLASE <> 'RGC' and CLASE <> 'RGP'"
        BCombo Me, Combo6, "Carteras", "Descripcion", "Codigo", 2, Format$(Fil), Cart
        If Combo6.Tag <> "" Then
            If Cart("Clase") = "V" Or Cart("Clase") = "D" Then
                EsV = True
                Combo1.Text = Combo6.Text
                Combo1.Tag = Combo6.Tag
                Frame2(1).Visible = True
                Combo1_KeyPress (13)
            Else
                EsV = False
                Text9.Text = ADecimal(gbSepDec, CDbl(FloatText2.Text) - CDbl(FloatText1.Text) - CDbl(Text16.Text))
                
                Text10.SetFocus
            End If
        End If
    End If
End Sub


Private Sub Command1_Click()
    Nro = InputBox("Ingrese Nº de Orden de Pago", "Búsqueda de Ordenes")
    If Not IsNumeric(Nro) Then Exit Sub
    If Val(Nro) > 0 Then TraigoxNro (Nro)
End Sub

Private Sub Command2_Click()
    LimpioIt2
    MeFijo
End Sub

Private Sub Command3D1_Click()
'    On Error GoTo ErrorHandler
    'DBengine.BeginTrans
    If Alta = True Then     'Registrar Pago
        If InStr(Permiso, "A") = 0 Then
            MsgBox "No tiene autorización para dar de Alta", vbCritical
            Exit Sub
        End If

        EncontroVal = 0
        ValidoDatos
        If EncontroVal = 0 Then Guardar
    Else    'Borrar Pago
        If InStr(Permiso, "B") = 0 Then
            MsgBox "No tiene autorización para Borrar", vbCritical
            Exit Sub
        End If

        puede1 = "NO"
        puede2 = "NO"
        borra1 = "NO"
        borra2 = "NO"
        Mov.Index = "Tipo+Nro"
        Mov.Seek "=", "PAGO", IntText1
        If Not Mov.NoMatch Then
            If Mov("Nro-a-Cta") <> "" Then
                If Mov("Nro-a-Cta") <> 0 Then
                    CtaCte.Index = "Deuda+Doc"
                    CtaCte.Seek "=", Mov("Nro-A-Cta"), "ACP"
                    If Not CtaCte.NoMatch Then
                        If CtaCte("Saldo") <> CtaCte("Importe") Then
                            'ya fue aplicada
                            MsgBox "El pago a cuenta ya fue aplicado. No se puede eliminar el pago", 16
                            puede1 = "NO"
                            borra1 = "NO"
                        Else
                            puede1 = "SI"
                            borra1 = "SI"
                        End If
                    End If
                Else
                    puede1 = "SI"
                    borra1 = "NO"
                End If
            Else
                puede1 = "SI"
                borra1 = "NO"
            End If
            If Mov("Nro-NC") <> "" Then
                If Mov("Nro-NC") <> 0 Then
                    CtaCte.Index = "Deuda+Doc"
                    CtaCte.Seek "=", Mov("Nro-NC"), "NC"
                    If Not CtaCte.NoMatch Then
                        If CtaCte("Saldo") <> CtaCte("Importe") Then
                            'ya fue aplicada
                            MsgBox "La NC ya fue aplicada. No se puede eliminar el pago", 16
                            puede2 = "NO"
                            borra2 = "NO"
                        Else
                            'Me fijo si está impresa
                            Fact.Index = "Nro-Int"
                            Fact.Seek "=", Mov("Nro-NC")
                            If Fact.NoMatch Then
                                If Fact("Nro-Fac") <> 0 Then
                                    puede2 = "SI"
                                    borra2 = "NO"
                                Else
                                    puede2 = "SI"
                                    borra2 = "SI"
                                End If
                            End If
                        End If
                    End If
                Else
                    puede2 = "SI"
                    borra2 = "SI"
                End If
            Else
                puede2 = "SI"
                borra2 = "SI"
            End If
            If puede1 = "SI" And puede2 = "SI" Then
                res = MsgBox("¿ Confirma eliminar el pago ?", 36)
                If res = 6 Then
                    Borrar
                    MsgBox "El pago ha sido borrado", 64, "ELIMINACION OK"
                    Command3D2_Click
                End If
            End If
        End If
    End If
    'DBEngine.CommitTrans
    Exit Sub

ErrorHandler:
    MsgBox "Operación Anulada", 16
    DBEngine.Rollback
    Command3D2_Click
    Exit Sub
End Sub

Private Sub Command3D2_Click()
    Limpiar
    IntText1.SetFocus
End Sub

Private Sub Command3D5_Click()
    Frame3D2.Visible = True
    If CDbl(FloatText2.Text) = 0 Then
        Command3D1.Enabled = True
        Command3D1.SetFocus
    Else
        AgrBut2.Enabled = True
        BorBut2.Enabled = True
        AgrBut2.SetFocus
    End If
End Sub

Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If Alta Then
        If KeyAscii = 13 Then
            If Not IsDate(DateText1) Then
                BorroFechaL DateText1
            Else
                Combo12.SetFocus
            End If
        End If
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub DateText2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText2 = "__/__/____" Then
            Text9.SetFocus
        Else
            If IsDate(DateText2) Then
                Text9.SetFocus
            Else
                BorroFechaL DateText2
            End If
        End If
    End If
End Sub


Private Sub DBGrid1_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    LeoDatosM ByVal RowBuf, StartLocation, ByVal ReadPriorRows, Matriz1, ByVal mFils1
End Sub


Private Sub DBGrid2_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    LeoDatosM ByVal RowBuf, StartLocation, ByVal ReadPriorRows, Matriz2, ByVal mFils2
End Sub


Private Sub DBGrid3_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    LeoDatosM ByVal RowBuf, StartLocation, ByVal ReadPriorRows, Matriz3, ByVal mFils3
End Sub


Private Sub DBGrid4_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    LeoDatosM ByVal RowBuf, StartLocation, ByVal ReadPriorRows, Matriz4, ByVal mFils4
End Sub


Private Sub FloatText4_GotFocus()
    Antes = CDbl(FloatText4.Text)
End Sub

Private Sub FloatText4_KeyPress(KeyAscii As Integer)
    If Alta Then
        If KeyAscii = 13 Then
            If IsNumeric(FloatText4) Then
                'Resto por si ya había ingresado
                FloatText2.Text = ADecimal(gbSepDec, CDbl(FloatText2.Text) - Antes + CDbl(FloatText4.Text))
               ' If CDbl(FloatText4.Text) = 0 Then
                    Command3D5.SetFocus
               ' Else
                    
               ' End If
            Else
                FloatText4.Text = ADecimal(gbSepDec, 0)
            End If
        End If
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Consultar", vbCritical
        Unload Me
    End If
    IntText1.SetFocus
End Sub

Private Sub Form_Load()
    Set Prov = DB.OpenRecordset("Proveedores")
    Set Fact = DB.OpenRecordset("Facturas Prv")
    Set ContP = DB.OpenRecordset("Contador Pagos")
    Set ContF = DB.OpenRecordset("Contador Fact Prv")
    Set Cart = DB.OpenRecordset("Carteras")
    Set CtaCte = DB.OpenRecordset("Cta Cte Prv")
    Set Mov = DB.OpenRecordset("Movimientos")
    Set ItMov = DB.OpenRecordset("Movimientos Items")

    Fil = "CLASE <> 'XC' and CLASE <> 'XP' and CLASE <> 'RGC' and CLASE <> 'RGP'"
    LlenoF "Carteras", Combo6, "Descripcion", Format$(Fil)
    Limpiar
    
    Permiso = qPermisos(ByVal gbNivel, "PRV05")
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Erase Matriz1
    Erase Matriz2
End Sub

Private Sub LlenoGrid1()
    Text2 = 0
    mFils1 = -1
    mCols1 = 6
    Erase Matriz1
    xCons = "Comprobantes Pdtes Prv"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Prov = Combo12.Tag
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
            Matriz1(5, F) = ADecimal(gbSepDec, Snp("Saldo"))
            Text2.Text = CDbl(Text2.Text) + CDbl(Snp("Saldo"))
            If F <> mFils1 - 1 Then Snp.MoveNext
        Next F
    End If
    Text2.Text = ADecimal(gbSepDec, Text2.Text)
    DBGrid1.Refresh
End Sub

Private Sub LlenoGrid3()
    mFils3 = -1
    mCols3 = 6
    Erase Matriz3
    Set Snp = Nothing
    xCons = "Comprobantes Cancelados Prv"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Pago = IntText1
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils3 = Snp.RecordCount
        ReDim Matriz3(mCols3, mFils3)
        For F = 0 To mFils3 - 1
            Matriz3(0, F) = F + 1
            Matriz3(1, F) = Snp("Registros del Pago Prv.Nro-Deuda")
            Matriz3(2, F) = Snp("Doc")
            Matriz3(3, F) = Snp("Letra") & " " & Format(Snp("Sucursal"), "0000") & "-" & Format(Snp("Nro-Fac"), "00000000")
            Matriz3(4, F) = Snp("Fecha")
            Matriz3(5, F) = ADecimal(gbSepDec, Snp("Cancelado"))
            If F <> mFils3 - 1 Then Snp.MoveNext
        Next F
    End If
    DBGrid3.Refresh
End Sub

Private Sub LlenoGrid2()
    mFils2 = -1
    mCols2 = 10
    Erase Matriz2
    xCons = "Valores del Pago Prv"
    Set QryVal = DB.QueryDefs(xCons)
    QryVal!Pago = IntText1.Text
    Set SnpVal = QryVal.OpenRecordset(dbOpenSnapshot)

    If SnpVal.RecordCount > 0 Then
        SnpVal.MoveLast: SnpVal.MoveFirst
        mFils2 = SnpVal.RecordCount
        ReDim Matriz2(mCols2, mFils2)
        For F = 0 To mFils2 - 1
            Matriz2(0, F) = F + 1
            Matriz2(1, F) = SnpVal("Carteras.Descripcion")
            Matriz2(2, F) = SnpVal("Cartera")
            Matriz2(3, F) = SnpVal("Comprobante")
            Matriz2(4, F) = SnpVal("Det-Banco")
            Matriz2(5, F) = SnpVal("Fecha-Vto")
          '  Matriz2(6, F) = SnpVal("Cuentas Contables.Descripcion")
          '  Matriz2(7, F) = SnpVal("Cta-Contable")
            Matriz2(8, F) = ADecimal(gbSepDec, SnpVal("Creditos"))
            Matriz2(9, F) = SnpVal("Nro-Int")
            If F <> mFils2 - 1 Then SnpVal.MoveNext
        Next F
    End If
    DBGrid2.Refresh
End Sub

Private Sub Guardar()
    'Alta
    ContP.MoveFirst
    ContP.Edit
    Cont = ContP("Ultimo")
    ContP("Ultimo") = Cont + 1
    ContP.Update
    Cont = ContP("Ultimo")
    IntText1 = Cont
    '-----------------------------------------------------------
    'Pago a cuenta
    If CDbl(FloatText4.Text) <> 0 Then GrabarAC
    'Movimientos
    GrabarMov
    'Cta. Cte.
    GrabarCC
    '-----------------------------------------------------------
    MsgBox "PAGO Nº : " & Trim(IntText1), 64, "GRABACION OK"
    
    ImpYaOP.IntText2.Text = Text3.Text
    ImpYaOP.IntText2.Tag = IntText1.Text
    ImpYaOP.IntText2.Locked = True
    ImpYaOP.Show 1
    
    Command3D2_Click
End Sub

Private Sub GrabarAC()
    'Miro último # Deuda
    ContF.MoveFirst
    ContF.Edit
    ContAC = ContF("Ultimo")
    ContF("Ultimo") = ContAC + 1
    ContF.Update
    ContAC = ContF("Ultimo")
    
    'Guardar registro A Cuenta
    CtaCte.AddNew
    CtaCte("Nro-Deuda") = ContAC
    CtaCte("Proveedor") = Combo12.Tag
    CtaCte("Fecha") = DateText1
    CtaCte("Debitos") = CDbl(FloatText4.Text)         '???
    CtaCte("Importe") = CDbl(FloatText4.Text) * (-1)   '???
    CtaCte("Saldo") = CDbl(FloatText4.Text) * (-1)     '???
    CtaCte("Doc") = "ACP"
    CtaCte("Mov_Int") = IIf(Check3.Value = 0, "N", "S")
    CtaCte.Update
End Sub

Private Sub GrabarCC()
    'Actualizo CTA CTE de cada comprobante
    For k = 0 To mFils3 - 1
        If CDbl(Matriz3(5, k)) <> 0 Then
            Deu = Trim(Matriz3(1, k))
            Docu = Trim(Matriz3(2, k))
            CtaCte.Index = "Deuda+Doc"
            CtaCte.Seek "=", Deu, Docu
            If Not CtaCte.NoMatch Then
                MInt = CtaCte("Mov_int")
                'Actualizo saldo
                CtaCte.Edit
                Sdo = CtaCte("Saldo")
                Sdo = Sdo - CDbl(Matriz3(5, k))
                CtaCte("Saldo") = ADecimal(gbSepDec, Sdo)
                CtaCte.Update
                'Registro pago
                CtaCte.AddNew
                CtaCte("Nro-Deuda") = Matriz3(1, k)
                CtaCte("Proveedor") = Combo12.Tag
                CtaCte("Nro-Pago") = IntText1
                CtaCte("Referencia") = Format(Text3.Text, "00000000")
                CtaCte("Fecha") = DateText1
                CtaCte("Importe") = CDbl(Matriz3(5, k)) * (-1)   '???????????????
                CtaCte("Saldo") = 0
                CtaCte("Doc") = "RE"
                CtaCte("Mov_Int") = MInt
                CtaCte.Update
            End If
        End If
    Next k
    'Guardar importe neto del Recibo
    CtaCte.AddNew
    CtaCte("Proveedor") = Combo12.Tag
    CtaCte("Nro-Pago") = IntText1
    CtaCte("Referencia") = Format(Text3, "00000000")
    CtaCte("Fecha") = DateText1
    CtaCte("Debitos") = CDbl(FloatText2.Text) - CDbl(FloatText4.Text)
    CtaCte("Importe") = 0
    CtaCte("Saldo") = 0
    CtaCte("Doc") = "RE"
    CtaCte("Mov_Int") = IIf(Check3.Value = 0, "N", "S")
    CtaCte.Update
End Sub

Private Sub GrabarMov()
    '-------------- Cabecera
    Mov.AddNew
    Mov("Tipo") = "PAGO"
    Mov("Numero") = IntText1
    Mov("Fecha") = DateText1
    Mov("Proveedor") = Combo12.Tag
    Mov("Detalle") = Trim(Text1.Text)
    Mov("Nro-OP") = Format(Text3.Text, "00000000")
    Mov("Neto") = FloatText2.Text
    If CDbl(FloatText4.Text) <> 0 Then
        'Guardar el # Deuda del registro A Cta. y el importe
        Mov("Nro-a-Cta") = ContAC
        Mov("Importe-a-Cta") = CDbl(FloatText4.Text)
        Mov("Cuenta-a-Cta") = "1100000"
    End If
    
    If CDbl(Text16.Text) > 0 Then
        'Guardar el importe retenido
        Mov("Importe-Retenc") = CDbl(Text16.Text)
        Mov("Imp-Ret-IB") = CDbl(Text13.Text)
        Mov("Imp-Ret-Gcias") = CDbl(Text14.Text)
        Mov("Imp-Ret-IVA") = CDbl(Text15.Text)
    End If
    
    Mov.Update
    '-------------- ACP
    If CDbl(FloatText4.Text) <> 0 Then
        ItMov.AddNew
        ItMov("Tipo") = "PAGO"
        ItMov("Numero") = IntText1.Text
        Cl = ""
        Ba = ""
        Cart.Index = "Descripcion"
        Cart.Seek "=", "ACP"
        If Not Cart.NoMatch Then
            ItMov("Cartera") = Cart("Codigo")   'ACP
            Cl = Cart("Clase")
            Ba = Cart("Banco")
        End If
        ItMov("Clase") = Cl
        ItMov("Banco") = Ba
        ItMov("Fecha") = DateText1.Text
        ItMov("Debitos") = FloatText4.Text
        ItMov("Importe") = CDbl(FloatText4.Text) * (-1)
        ItMov("Cta-Contable") = "1100000"
        ItMov.Update
    End If
    '-------------- Items
    For i = 0 To mFils3 - 1
        If CDbl(Matriz3(5, i)) <> 0 Then
            ItMov.AddNew
            ItMov("Tipo") = "PAGO"
            ItMov("Numero") = IntText1
            Cl = ""
            Ba = ""
            Ct = ""
            Cart.Index = "Descripcion"
            Cart.Seek "=", Matriz3(2, i)
            If Not Cart.NoMatch Then
                ItMov("Cartera") = Cart("Codigo")
                Cl = Cart("Clase")
                Ba = Cart("Banco")
                Ct = Cart("Cta-Contable")
            End If
            ItMov("Clase") = Cl
            ItMov("Banco") = Ba
            ItMov("Cta-Contable") = Ct
            ItMov("Nro-Int") = Matriz3(1, i)
            If Matriz3(3, i) <> "" Then ItMov("Comprobante") = Matriz3(3, i)
            ItMov("Fecha") = DateText1
            Deb = 0
            Cred = 0
            If Matriz3(2, i) = "FAP" Or Matriz3(2, i) = "NDP" Then
                Cred = Matriz3(5, i)
                Deb = 0
                ItMov("Importe") = Cred
            End If
            If Matriz3(2, i) = "NCP" Or Matriz3(2, i) = "ACP" Then
                Cred = 0
                Deb = Matriz3(5, i)
                ItMov("Importe") = Deb
            End If
            ItMov("Debitos") = Deb
            ItMov("Creditos") = Cred
            If Cl = "C" Or Cl = "O" Then ItMov("Saldo") = Matriz3(5, i)
            ItMov.Update
        End If
    Next i
    '------------------------------------------------------------
    'Contador cheques
    UltVD = 0
    ContF.MoveFirst
    UltVD = ContF("Ultimo")
    '-------------- Valores
    For i = 0 To mFils2 - 1
        ItMov.AddNew
        ItMov("Tipo") = "PAGO"
        ItMov("Numero") = IntText1
        ItMov("Cartera") = Matriz2(2, i)
        Cl = ""
        Ba = ""
        Cart.Index = "Codigo"
        Cart.Seek "=", Matriz2(2, i)
        If Not Cart.NoMatch Then
            Cl = Cart("Clase")
            Ba = Cart("Banco")
        End If
        ItMov("Clase") = Cl
        ItMov("Banco") = Ba
        '26/01/06
        'Parche trucho para q no tome los chq 3º en el libro banco
        'para no borrarle el banco = 1 en la cartera 6 (x las dudas)
        If ItMov("Cartera") = 6 Then Ba = 0
        '----------------------------------------------------------
        If Cl = "C" Or Cl = "O" Then
            UltVD = UltVD + 1
            ItMov("Nro-Int") = UltVD
        End If
        '-- Si se paga con cheque recibido le guardo el nro. int.
        ' para buscarlo si después lo tiene que anular ------------
        If Cl = "V" Or Cl = "D" Then ItMov("Nro-Int") = Matriz2(9, i)
        '----------------------------------------------------------
        ItMov("Comprobante") = Matriz2(3, i)
        ItMov("Det-Banco") = Matriz2(4, i)
        ItMov("Fecha") = DateText1
        ItMov("Fecha-Vto") = Matriz2(5, i)
        ItMov("Creditos") = Matriz2(8, i)
        ItMov("Importe") = Matriz2(8, i)
        If Cl = "C" Or Cl = "O" Then ItMov("Saldo") = Matriz2(8, i)
        ItMov("Cta-Contable") = Matriz2(7, i)
        ItMov.Update
        'Esto es por si paga con un cheque recibido
        '------------------------------------------------------
        'Si es V o D le actualizo el saldo
        If Cl = "V" Or Cl = "D" Then
            ItMov.Index = "Tipo+NInt"
            ItMov.Seek "=", "COBR", Trim(Matriz2(9, i))
            If Not ItMov.NoMatch Then
                ItMov.Edit
                ItMov("Saldo") = 0
                ItMov.Update
            End If
        End If
        '------------------------------------------------------
    Next i
    ContF.Edit
    ContF("Ultimo") = UltVD
    ContF.Update
End Sub

Private Sub IntText1_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub IntText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IntText1 = "" Then IntText1 = 0
        If Not IsNumeric(IntText1) Then
            IntText1 = 0
            Exit Sub
        Else
            Command1.Enabled = False
            Mov.Index = "Tipo+Nro"
            Mov.Seek "=", "PAGO", IntText1
            If Mov.NoMatch Then     'Alta
                Alta = True
                Command3D1.Caption = "&Registrar Pago"
                Command3D5.Enabled = True
                
                Set xOP = DB.OpenRecordset("SELECT Max([MOVIMIENTOS].[NRO-OP])+1 AS ProxOP FROM MOVIMIENTOS")
                If xOP.RecordCount > 0 Then
                    xOP.MoveFirst
                    Text3.Text = Format(xOP("ProxOP"), "00000000")
                End If
                Set xOP = Nothing
                
                DateText1 = Date
                DateText1.SetFocus
            Else        'Consulta / Modificación
                Alta = False
                Command3D1.Caption = "&Borrar Pago"
                TraigoDatos
                Command3D2.SetFocus
            End If
            IntText1.Locked = True
        End If
    End If
End Sub


Private Sub Limpiar()
    Text2 = 0
    mFils1 = -1
    mCols1 = 6
    Erase Matriz1
    DBGrid1.Refresh
    mFils2 = -1
    mCols2 = 10
    Erase Matriz2
    DBGrid2.Refresh
    Text1.Text = ""
    Text3.Text = ""
    Combo12.Clear: Combo12.Text = "": Combo12.Tag = ""
    BorroFechaL DateText1
    IntText1.Text = 0: IntText1.Locked = False
    FloatText1.Text = ADecimal(gbSepDec, 0)
    FloatText2.Text = ADecimal(gbSepDec, 0)
    FloatText4.Text = ADecimal(gbSepDec, 0)
    Frame3D1.Visible = False
    Frame3D2.Visible = False
    Command3D1.Enabled = False
    Command1.Enabled = True
    Alta = False
    Check3.Value = 0
    '-----------
    Text7 = ADecimal(gbSepDec, 0)
    Text16 = ADecimal(gbSepDec, 0)
    Text13 = ADecimal(gbSepDec, 0)
    Text14 = ADecimal(gbSepDec, 0)
    Text15 = ADecimal(gbSepDec, 0)
    mFils3 = -1
    mCols3 = 6
    Erase Matriz3
    DBGrid3.Refresh
    LimpioIt
    LimpioVal
    AgrBut.Enabled = False
    AgrBut2.Enabled = False
    BorBut.Enabled = False
    BorBut2.Enabled = False
    Frame1.Visible = False
    '-----------
    LimpioIt2
    mFils4 = -1
    mCols4 = 10
    Erase Matriz4
    DBGrid4.Refresh
    Frame2(1).Visible = False
    Frame2(0).Visible = False
End Sub

Private Sub MeFijo()
    ft1 = ADecimal(gbSepDec, CDbl(FloatText1.Text))
    ft216 = ADecimal(gbSepDec, CDbl(FloatText2.Text) - CDbl(Text16.Text))
    If ft1 = ft216 Then
        Command3D1.Enabled = True
    'Lo cambio x las retenciones
    'If Val(FloatText1) = Val(FloatText2) Then
        Command3D1.Enabled = True
        Text1.SetFocus
    Else
        Command3D1.Enabled = False
        AgrBut2.SetFocus
    End If
End Sub

Private Sub Label20_Click()
    Frame2(0).Visible = True
    Text13.SetFocus
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    If Alta Then
        If KeyAscii = 13 Then
            Text1.Text = UCase$(Text1.Text)
            If Command3D1.Enabled = True Then Command3D1.SetFocus
        End If
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub Text10_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text11.SetFocus
    End If
End Sub


Private Sub Text11_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        DateText2.SetFocus
    End If
End Sub


Private Sub Text12_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        X = Val(Text12)       'X = #
        fff = -1
        For k = 0 To mFils2 - 1
            If Val(Matriz2(0, k)) = X Then
                fff = k
                Impor = CDbl(Matriz2(8, k))
                Exit For
            End If
        Next k
        If fff >= 0 Then
            r = MsgBox("¿Confirma la eliminación del ítem # " & Text12 & "?", 36)
            If r = 6 Then
                FloatText1.Text = ADecimal(gbSepDec, CDbl(FloatText1.Text) - Impor)
                BorroFilaM DBGrid2, ByVal fff, Matriz2, mFils2, mCols2
                Renumero2
            End If
        End If
        LimpioVal
        Frame1.Visible = False
        MeFijo
    End If
End Sub


Private Sub Text13_GotFocus()
    SendKeys "{Home}+{End}"
End Sub


Private Sub Text13_KeyPress(KeyAscii As Integer)
    If Alta Then
        If KeyAscii = 13 Then
            If IsNumeric(Text13.Text) Then
                Text13.Text = ADecimal(gbSepDec, Text13.Text)
                Text14.SetFocus
            Else
                Text13 = ""
            End If
        End If
    Else
        KeyAscii = 0
        Frame2(0).Visible = False
    End If
End Sub


Private Sub Text14_GotFocus()
    SendKeys "{Home}+{End}"
End Sub


Private Sub Text14_KeyPress(KeyAscii As Integer)
    If Alta Then
        If KeyAscii = 13 Then
            If IsNumeric(Text14.Text) Then
                Text14.Text = ADecimal(gbSepDec, Text14.Text)
                Text15.SetFocus
            Else
                Text14 = ""
            End If
        End If
    Else
        KeyAscii = 0
    End If
End Sub


Private Sub Text15_GotFocus()
    SendKeys "{Home}+{End}"
End Sub


Private Sub Text15_KeyPress(KeyAscii As Integer)
    If Alta Then
        If KeyAscii = 13 Then
            If IsNumeric(Text15.Text) Then
                Text15.Text = ADecimal(gbSepDec, Text15.Text)
                Text16.Text = ADecimal(gbSepDec, CDbl(Text13.Text) + CDbl(Text14.Text) + CDbl(Text15.Text))
                Frame2(0).Visible = False
                
                If CDbl(Text16.Text) = 0 Then
                    Command3D5.SetFocus
                Else
                    If CDbl(Text16.Text) > CDbl(FloatText2.Text) Then
                        Text16.Text = ""
                    End If
                End If
            Else
                Text15.Text = ""
            End If
        End If
    Else
        KeyAscii = 0
    End If
End Sub


Private Sub Text3_KeyPress(KeyAscii As Integer)
    If Alta Then
        If KeyAscii = 13 Then
            KeyAscii = 0
            If Text3.Text <> "" Then
                If IsNumeric(Text3.Text) Then
                    Text3.Text = Format(Text3.Text, "00000000")
                    Text1.SetFocus
                Else
                    Text3.Text = ""
                End If
            Else
                Text3.SetFocus
            End If
        End If
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub TraigoDatos()
    If IsDate(Mov("Fecha")) Then DateText1 = Mov("Fecha")
    Traigo Me, Prov, "Codigo", Mov("Proveedor"), "Razon-Social", Combo12
    If Mov("Proveedor") <> "" Then Combo12.Tag = Mov("Proveedor")
    If Mov("Nro-OP") <> "" Then Text3 = Mov("Nro-OP")
    If Mov("Detalle") <> "" Then Text1 = Mov("Detalle")
    If Mov("Neto") <> "" Then
        FloatText2.Text = ADecimal(gbSepDec, Mov("Neto"))
        FloatText1.Text = ADecimal(gbSepDec, Mov("Neto"))
    End If
    If Mov("Importe-a-Cta") <> "" Then FloatText4.Text = ADecimal(gbSepDec, Mov("Importe-a-Cta"))
    
    If Mov("Importe-Retenc") <> "" Then Text16.Text = ADecimal(gbSepDec, Mov("Importe-Retenc"))
 
    'Lo nuevo ---
    If Mov("Imp-Ret-IB") <> "" Then Text13.Text = ADecimal(gbSepDec, Mov("Imp-Ret-IB"))
    If Mov("Imp-Ret-Gcias") <> "" Then Text14.Text = ADecimal(gbSepDec, Mov("Imp-Ret-Gcias"))
    If Mov("Imp-Ret-IVA") <> "" Then Text15.Text = ADecimal(gbSepDec, Mov("Imp-Ret-IVA"))
    
    '---------------------------
    Frame3D1.Visible = True
    Command3D1.Enabled = True
    Command3D5.Enabled = False
    LlenoGrid1
    LlenoGrid3
    LlenoGrid2
    Frame3D2.Visible = True
End Sub

Private Sub TraigoPdtes()
    LlenoGrid1
    If mFils1 > 0 Then
        Command3D1.Enabled = False
        Frame3D1.Visible = True
    Else
        Command3D1.Enabled = False
        Frame3D1.Visible = True
    End If
End Sub

Private Sub ValidoDatos()
    If Not IsDate(DateText1) Then
        EncontroVal = 1
        DateText1.SetFocus
        Exit Sub
    End If
    Valido Me, Prov, "Razon-Social", Combo12.Text, "Codigo", Combo12
    If EncontroVal = 1 Then
        Combo12.Text = ""
        Combo12.SetFocus
        Exit Sub
    End If
    'Si no ingresó nada
    If mFils3 <= 0 And CDbl(FloatText4.Text) = 0 Then
        EncontroVal = 1
        Exit Sub
    End If
End Sub

Private Sub Text4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text4) Then
            If Val(Text4) = 0 Then
                Text4 = ""
                Exit Sub
            End If
            'Si agrega
            If op = "A" Then
                'Chequeo que no se repita
                For k = 0 To mFils3 - 1
                    If Val(Matriz3(0, k)) = Val(Text4) Then
                        MsgBox "Item repetido", vbCritical
                        LimpioIt
                        AgrBut.SetFocus
                        Exit Sub
                    End If
                Next k
                'Busco renglón (resto 1 porque numeré las filas a partir de 1, no de 0
                X = Val(Text4) - 1
                If X > mFils1 - 1 Then
                    Text4 = ""
                Else
                    Text5.Enabled = True
                    Text5 = Matriz1(5, X)
                    Text5.SetFocus
                End If
            Else
                'Si borra
                X = Val(Text4)       'X = #
                fff = -1
                For k = 0 To mFils3 - 1
                    If Val(Matriz3(0, k)) = X Then
                        fff = k
                        Text5 = Matriz3(5, k)
                        Exit For
                    End If
                Next k
                If fff >= 0 Then
                    r = MsgBox("¿Confirma la eliminación del ítem # " & Text4 & "?", 36)
                    If r = 6 Then
                        FloatText2.Text = ADecimal(gbSepDec, CDbl(FloatText2.Text) - CDbl(Text5.Text))
                        BorroFilaM DBGrid3, ByVal fff, Matriz3, mFils3, mCols3
                    End If
                End If
                LimpioIt
                AgrBut.SetFocus
            End If
        Else
            Text4 = ""
        End If
    End If
End Sub


Private Sub Text5_GotFocus()
    Text5.SelStart = 0
    Text5.SelLength = Len(Text5.Text)
End Sub

Private Sub Text5_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text5) Then
            X = Val(Text4) - 1    '# ítem
            'Chequeo importe
            If Abs(CDbl(Text5.Text)) > Abs(CDbl(Matriz1(5, X))) Then Text5.Text = Matriz1(5, X)
            'Agrego línea con los datos de la matriz original, pero con el importe cancelado
            If mFils3 < 0 Then mFils3 = 0
            mFils3 = mFils3 + 1
            ReDim Preserve Matriz3(mCols3, mFils3)
            '-------------------------------------
            Matriz3(0, mFils3 - 1) = Matriz1(0, X)
            Matriz3(1, mFils3 - 1) = Matriz1(1, X)
            Matriz3(2, mFils3 - 1) = Matriz1(2, X)
            Matriz3(3, mFils3 - 1) = Matriz1(3, X)
            Matriz3(4, mFils3 - 1) = Matriz1(4, X)
            Matriz3(5, mFils3 - 1) = Text5
            '-------------------------------------
            DBGrid3.Refresh
            FloatText2.Text = ADecimal(gbSepDec, CDbl(FloatText2.Text) + CDbl(Text5.Text))
            LimpioIt
            AgrBut.SetFocus
        Else
            Text5 = ADecimal(gbSepDec, 0)
        End If
    End If
End Sub


Private Sub Text6_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text6) Then
            If Val(Text6) = 0 Then
                Text6 = ""
                Exit Sub
            End If
            'Busco renglón
            X = Val(Text6) - 1
            '----------------------
            If X > mFils4 - 1 Then
                Text6 = ""
            Else
                'Chequeo que no se repita en la otra grilla
                For k = 0 To mFils4 - 1
                   ' If Val(Matriz3(9, k)) = Val(Matriz4(8, X)) Then
                   '     MsgBox "Item repetido", vbCritical
                   '     LimpioIt2
                   '     MeFijo
                   '     Exit Sub
                   ' End If
                Next k
                Text7 = Matriz4(7, X)
                Text7_KeyPress (13)
            End If
        Else
            Text6 = ""
        End If
    End If
End Sub


Private Sub Text7_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text7) Then
            X = Val(Text6) - 1    '# ítem
            '-------------------------------------
            Text10 = Matriz4(1, X)
            Text11 = Matriz4(3, X)
            DateText2 = Matriz4(2, X)
            Text8 = Matriz4(8, X)
            Text9 = Text7
            LimpioIt2
            Text9_KeyPress (13)
            '-------------------------------------
        Else
            Text7 = ADecimal(gbSepDec, 0)
        End If
    End If
End Sub


Private Sub Text9_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text9) Then
            EncontroVal = 0
            ValidoVal
            If EncontroVal = 0 Then
                'Agrego la línea
                If mFils2 < 0 Then mFils2 = 0
                mFils2 = mFils2 + 1
                ReDim Preserve Matriz2(mCols2, mFils2)
                Matriz2(0, mFils2 - 1) = mFils2
                Matriz2(1, mFils2 - 1) = Combo6.Text
                Matriz2(2, mFils2 - 1) = Combo6.Tag
                Matriz2(3, mFils2 - 1) = Text10
                Matriz2(4, mFils2 - 1) = Text11
                If IsDate(DateText2) Then Matriz2(5, mFils2 - 1) = DateText2
          '      Matriz2(6, mFils2 - 1) = Combo4.Text
          '      Matriz2(7, mFils2 - 1) = Combo4.Tag
                Matriz2(8, mFils2 - 1) = Text9
                Matriz2(9, mFils2 - 1) = Text8
                DBGrid2.Refresh
                '---------------
                FloatText1.Text = ADecimal(gbSepDec, CDbl(FloatText1.Text) + CDbl(Text9.Text))
                LimpioVal
                MeFijo
            End If
        Else
            Text9 = ADecimal(gbSepDec, 0)
        End If
    End If
End Sub


