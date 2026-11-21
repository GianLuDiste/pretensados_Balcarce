VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form PagosVs 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Pagos varios"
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
   Icon            =   "PagosVs.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7200
   ScaleWidth      =   10995
   Begin VB.TextBox Text6 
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
      Left            =   5160
      MaxLength       =   50
      TabIndex        =   2
      Text            =   "Text6"
      Top             =   120
      Width           =   3735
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
      Left            =   10080
      Picture         =   "PagosVs.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Buscar"
      Top             =   120
      Width           =   735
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
      Height          =   495
      Left            =   9000
      TabIndex        =   3
      Top             =   120
      Width           =   975
   End
   Begin VB.Frame Frame3D2 
      Height          =   3135
      Left            =   120
      TabIndex        =   34
      Top             =   3960
      Width           =   10770
      Begin VB.Frame Frame1 
         Height          =   855
         Left            =   9480
         TabIndex        =   47
         Top             =   720
         Visible         =   0   'False
         Width           =   1095
         Begin VB.TextBox Text12 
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
            TabIndex        =   19
            Text            =   "0"
            Top             =   360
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
            TabIndex        =   48
            Top             =   360
            Width           =   105
         End
      End
      Begin VB.CommandButton Command3D1 
         Appearance      =   0  'Flat
         Caption         =   "&Registrar Pago"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   9480
         TabIndex        =   52
         Top             =   720
         Width           =   1095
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
         Left            =   3600
         MaxLength       =   100
         TabIndex        =   27
         Text            =   "Text1"
         Top             =   2640
         Width           =   4215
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
         Left            =   1320
         MaxLength       =   20
         TabIndex        =   26
         Text            =   "Text3"
         Top             =   2640
         Width           =   1335
      End
      Begin VB.TextBox FloatText1 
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
         ForeColor       =   &H000000C0&
         Height          =   285
         Left            =   9240
         Locked          =   -1  'True
         TabIndex        =   28
         TabStop         =   0   'False
         Text            =   "0.00"
         Top             =   2640
         Width           =   1335
      End
      Begin VB.CommandButton AgrBut2 
         Appearance      =   0  'Flat
         Caption         =   "Agregar"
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
         TabIndex        =   17
         Top             =   480
         Width           =   735
      End
      Begin VB.CommandButton BorBut2 
         Appearance      =   0  'Flat
         Caption         =   "Borrar"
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
         TabIndex        =   18
         Top             =   1080
         Width           =   735
      End
      Begin VB.ComboBox Combo4 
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
         Left            =   7320
         Sorted          =   -1  'True
         TabIndex        =   24
         Text            =   "Combo4"
         Top             =   2040
         Width           =   1935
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
         Left            =   9360
         TabIndex        =   25
         Text            =   "0.00"
         Top             =   2040
         Width           =   1212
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
         Left            =   3600
         MaxLength       =   18
         TabIndex        =   22
         Text            =   "Text11"
         Top             =   2040
         Width           =   2535
      End
      Begin VB.TextBox Text10 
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
         Left            =   2280
         TabIndex        =   21
         Text            =   "0"
         Top             =   2040
         Width           =   1212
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
         TabIndex        =   20
         Text            =   "Combo6"
         Top             =   2040
         Width           =   2052
      End
      Begin MSDBGrid.DBGrid DBGrid2 
         Height          =   1215
         Left            =   120
         OleObjectBlob   =   "PagosVs.frx":074C
         TabIndex        =   30
         Top             =   480
         Width           =   8415
      End
      Begin MSMask.MaskEdBox DateText2 
         Height          =   300
         Left            =   6240
         TabIndex        =   23
         Top             =   2040
         Width           =   1005
         _ExtentX        =   1773
         _ExtentY        =   529
         _Version        =   327680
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
      Begin VB.Line Line2 
         BorderColor     =   &H00FFFFFF&
         X1              =   10560
         X2              =   120
         Y1              =   2520
         Y2              =   2520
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
         Left            =   3000
         TabIndex        =   51
         Top             =   2640
         Width           =   495
      End
      Begin VB.Label Label5 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nro. de Orden"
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
         TabIndex        =   50
         Top             =   2640
         Width           =   1005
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
         Left            =   8160
         TabIndex        =   49
         Top             =   2640
         Width           =   930
      End
      Begin VB.Label Label14 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Cta. Contable"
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
         Left            =   7680
         TabIndex        =   46
         Top             =   1800
         Width           =   960
      End
      Begin VB.Label Label19 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Importe"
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
         Left            =   9720
         TabIndex        =   45
         Top             =   1800
         Width           =   525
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
         Left            =   6360
         TabIndex        =   44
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
         Left            =   4320
         TabIndex        =   43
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
         Left            =   2400
         TabIndex        =   42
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
         Left            =   840
         TabIndex        =   41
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
         TabIndex        =   40
         Top             =   240
         Width           =   8415
      End
   End
   Begin VB.Frame Frame3D1 
      Height          =   3375
      Left            =   120
      TabIndex        =   33
      Top             =   600
      Visible         =   0   'False
      Width           =   10770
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
         Left            =   120
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   8
         Top             =   2520
         Width           =   855
      End
      Begin VB.TextBox Text13 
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
         Left            =   6720
         MaxLength       =   50
         TabIndex        =   13
         Text            =   "Text13"
         Top             =   2520
         Width           =   2535
      End
      Begin VB.TextBox Text8 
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
         Left            =   2640
         MaxLength       =   50
         TabIndex        =   15
         Text            =   "Text8"
         Top             =   2880
         Width           =   4815
      End
      Begin VB.TextBox Text7 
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
         Left            =   4680
         MaxLength       =   50
         TabIndex        =   12
         Text            =   "Text7"
         Top             =   2520
         Width           =   1215
      End
      Begin VB.TextBox Text2 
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
         Left            =   960
         MaxLength       =   12
         TabIndex        =   10
         Text            =   "Text2"
         Top             =   2520
         Width           =   1335
      End
      Begin VB.Frame Frame2 
         Height          =   855
         Left            =   9600
         TabIndex        =   53
         Top             =   1560
         Visible         =   0   'False
         Width           =   975
         Begin VB.TextBox Text4 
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
            Left            =   360
            TabIndex        =   9
            Text            =   "0"
            Top             =   360
            Width           =   375
         End
         Begin VB.Label Label9 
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
            Left            =   120
            TabIndex        =   54
            Top             =   360
            Width           =   105
         End
      End
      Begin VB.CommandButton Command3D5 
         Appearance      =   0  'Flat
         Caption         =   "&OK"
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
         Left            =   9600
         TabIndex        =   7
         Top             =   1680
         Width           =   975
      End
      Begin VB.CommandButton BorBut 
         Appearance      =   0  'Flat
         Caption         =   "Borrar"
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
         Left            =   9600
         TabIndex        =   6
         Top             =   960
         Width           =   975
      End
      Begin VB.CommandButton AgrBut 
         Appearance      =   0  'Flat
         Caption         =   "Agregar"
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
         Left            =   9600
         TabIndex        =   5
         Top             =   360
         Width           =   975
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
         Left            =   8160
         TabIndex        =   16
         Text            =   "0.00"
         Top             =   2880
         Width           =   1065
      End
      Begin VB.TextBox FloatText2 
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
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   9360
         Locked          =   -1  'True
         TabIndex        =   29
         TabStop         =   0   'False
         Text            =   "0.00"
         Top             =   2880
         Width           =   1245
      End
      Begin MSDBGrid.DBGrid DBGrid3 
         Height          =   1935
         Left            =   120
         OleObjectBlob   =   "PagosVs.frx":1C7A
         TabIndex        =   38
         Top             =   480
         Width           =   9285
      End
      Begin MSMask.MaskEdBox DateText3 
         Height          =   300
         Left            =   3120
         TabIndex        =   11
         Top             =   2520
         Width           =   1005
         _ExtentX        =   1773
         _ExtentY        =   529
         _Version        =   327680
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
      Begin MSMask.MaskEdBox DateText4 
         Height          =   300
         Left            =   840
         TabIndex        =   14
         Top             =   2880
         Width           =   1005
         _ExtentX        =   1773
         _ExtentY        =   529
         _Version        =   327680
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
      Begin VB.Label Label16 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "R.Social"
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
         Left            =   6000
         TabIndex        =   60
         Top             =   2520
         Width           =   600
      End
      Begin VB.Label Label15 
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
         Left            =   2040
         TabIndex        =   59
         Top             =   2880
         Width           =   495
      End
      Begin VB.Label Label13 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Cbte."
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
         Left            =   4200
         TabIndex        =   58
         Top             =   2520
         Width           =   375
      End
      Begin VB.Label Label11 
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
         Left            =   120
         TabIndex        =   57
         Top             =   2880
         Width           =   645
      End
      Begin VB.Label Label10 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fec. Emi."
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
         Left            =   2400
         TabIndex        =   56
         Top             =   2520
         Width           =   660
      End
      Begin VB.Label Label3 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Doc."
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
         TabIndex        =   55
         Top             =   2520
         Width           =   345
      End
      Begin VB.Label Label6 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Importe"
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
         Left            =   7560
         TabIndex        =   39
         Top             =   2880
         Width           =   525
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
         TabIndex        =   37
         Top             =   240
         Width           =   9285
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
         Left            =   9480
         TabIndex        =   35
         Top             =   2640
         Width           =   945
      End
   End
   Begin VB.TextBox IntText1 
      ForeColor       =   &H000000FF&
      Height          =   285
      Left            =   840
      TabIndex        =   0
      Text            =   "0"
      Top             =   120
      Width           =   1215
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   2880
      TabIndex        =   1
      Top             =   150
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   529
      _Version        =   327680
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
      Caption         =   "Razón Social"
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
      Left            =   4080
      TabIndex        =   36
      Top             =   150
      Width           =   945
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
      Left            =   2280
      TabIndex        =   32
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
      TabIndex        =   31
      Top             =   150
      Width           =   600
   End
End
Attribute VB_Name = "PagosVs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Ctas As Recordset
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

Dim mFils3 As Long
Dim mCols3 As Long
Dim Matriz3()

Dim puede1 As String
Dim puede2 As String
Dim borra1 As String
Dim borra2 As String
Dim Alta As Integer

Private Sub Borro()
    'Actualizo CTA CTE de cada comprobante
    CtaCte.Index = "Deuda+Doc"
    For k = 0 To mFils3 - 1
        If Val(Matriz3(5, k)) <> 0 Then
            Nro = Matriz3(1, k)
            Doc = Matriz3(2, k)
            'Busco Comprobante
            CtaCte.Seek "=", Nro, Doc
            If Not CtaCte.NoMatch Then
                'Actualizo saldo
                CtaCte.Edit
                Sdo = CtaCte("Saldo")
                Sdo = Sdo + Val(Matriz3(5, k))
                CtaCte("Saldo") = Sdo
                CtaCte.Update
            End If
        End If
    Next k
    'Borro Recibos
    DB.Execute "Delete from [CTA CTE PRV] where DOC = 'RE' and [NRO-PAGO] = " & IntText1
    'Borro ACP y NC
    If borra1 = "SI" Then
        DB.Execute "Delete * from [CTA CTE PRV] where [NRO-DEUDA] = " & Mov("Nro-a-Cta") & " and DOC = 'ACP'"
    End If
    If borra2 = "SI" Then
        DB.Execute "Delete * from [CTA CTE PRV] where [NRO-DEUDA] = " & Mov("Nro-NC") & " and DOC = 'NC'"
    End If
    'Borro Movimientos
    DB.Execute "Delete * from MOVIMIENTOS where TIPO = 'PVAR' and NUMERO = " & IntText1
    DB.Execute "Delete * from [MOVIMIENTOS ITEMS] where TIPO = 'PVAR' and NUMERO = " & IntText1
End Sub

Private Sub LimpioIt()
    Combo1.ListIndex = -1
    Text2 = ""
    Text7 = ""
    Text13 = ""
    Text8 = ""
    Text5 = ""
    Call BorroFechaL(DateText3)
    Call BorroFechaL(DateText4)
    Combo1.Enabled = False
    Text2.Enabled = False
    Text7.Enabled = False
    Text13.Enabled = False
    Text8.Enabled = False
    Text5.Enabled = False
    DateText3.Enabled = False
    DateText4.Enabled = False
    AgrBut.Enabled = True
    BorBut.Enabled = True
End Sub

Private Sub LimpioVal()
    Combo6.Text = "": Combo6.Tag = ""
    Text10 = ""
    Text11 = ""
    Call BorroFechaL(DateText2)
    Combo4.Text = "": Combo4.Tag = ""
    Text9 = "0.00"
    Combo6.Enabled = False
    Text10.Enabled = False
    Text11.Enabled = False
    DateText2.Enabled = False
    Combo4.Enabled = False
    Text9.Enabled = False
    AgrBut2.Enabled = True
    BorBut2.Enabled = True
End Sub


Private Sub Renumero()
    For i = 0 To mFils3 - 1
        Matriz3(0, i) = i + 1
    Next i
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
        IntText1 = Mov("Numero")
        Call IntText1_KeyPress(13)
    End If
End Sub

Private Sub ValidoIt()
    If Combo1.ListIndex = -1 Then
        EncontroVal = 1
        Combo1.SetFocus
        Exit Sub
    End If
    If Text2 = "" Then
        EncontroVal = 1
        Text2.SetFocus
        Exit Sub
    End If
    If DateText3 <> "__/__/____" Then
        If Not IsDate(DateText3) Then
            EncontroVal = 1
            Call BorroFechaL(DateText3)
            DateText3.SetFocus
            Exit Sub
        End If
    End If
    If Text7 = "" Then
        EncontroVal = 1
        Text7.SetFocus
        Exit Sub
    End If
    If Text13 = "" Then
        EncontroVal = 1
        Text13.SetFocus
        Exit Sub
    End If
    If DateText4 <> "__/__/____" Then
        If Not IsDate(DateText4) Then
            EncontroVal = 1
            Call BorroFechaL(DateText4)
            DateText4.SetFocus
            Exit Sub
        End If
    End If
    If Val(Text5) = 0 Then
        EncontroVal = 1
        Text5 = ""
        Text5.SetFocus
        Exit Sub
    End If
End Sub

Private Sub ValidoVal()
    Call Valido(Me, Cart, "Descripcion", Combo6.Text, "Codigo", Combo6)
    If EncontroVal = 1 Then
        Combo6.Text = ""
        Combo6.Tag = ""
        Combo6.SetFocus
        Exit Sub
    End If
    If DateText2 <> "__/__/____" Then
        If Not IsDate(DateText2) Then
            EncontroVal = 1
            Call BorroFechaL(DateText2)
            DateText2.SetFocus
            Exit Sub
        End If
    End If
    Call Valido(Me, Ctas, "Descripcion", Combo4.Text, "Codigo", Combo4)
    If EncontroVal = 1 Then
        Combo4.Text = ""
        Combo4.Tag = ""
        Combo4.SetFocus
        Exit Sub
    End If
End Sub

Private Sub AgrBut_Click()
    Combo1.Enabled = True
    Text2.Enabled = True
    DateText3.Enabled = True
    Text7.Enabled = True
    Text13.Enabled = True
    DateText4.Enabled = True
    Text8.Enabled = True
    Text5.Enabled = True
    Combo1.SetFocus
End Sub

Private Sub AgrBut2_Click()
    Combo6.Enabled = True
    Text10.Enabled = True
    Text11.Enabled = True
    DateText2.Enabled = True
    Combo4.Enabled = True
    Text9.Enabled = True
    DateText2 = DateText1
    Combo6.SetFocus
End Sub

Private Sub BorBut_Click()
    Text4 = ""
    Frame2.Visible = True
    Text4.SetFocus
End Sub


Private Sub BorBut2_Click()
    Text12 = ""
    Frame1.Visible = True
    Text12.SetFocus
End Sub



Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo1.ListIndex >= 0 Then
            Text2.SetFocus
        End If
    End If
End Sub

Private Sub DateText3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText3 = "__/__/____" Then
            Text7.SetFocus
        Else
            If IsDate(DateText3) Then
                Text7.SetFocus
            Else
                Call BorroFechaL(DateText3)
            End If
        End If
    End If
End Sub


Private Sub DateText4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText4 = "__/__/____" Then
            Text8.SetFocus
        Else
            If IsDate(DateText4) Then
                Text8.SetFocus
            Else
                Call BorroFechaL(DateText4)
            End If
        End If
    End If
End Sub


Private Sub Text13_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        DateText4.SetFocus
    End If
End Sub


Private Sub Text2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text2 <> "" Then DateText3.SetFocus
    End If
End Sub


Private Sub Text6_KeyPress(KeyAscii As Integer)
    If Alta Then
        If KeyAscii = 13 Then
            If Text6 <> "" Then
                Frame3D1.Visible = True
                mFils2 = -1
                Erase Matriz2
                DBGrid2.Refresh
                mFils3 = -1
                Erase Matriz3
                DBGrid3.Refresh
                AgrBut.Enabled = True
                BorBut.Enabled = True
                AgrBut.SetFocus
            End If
        End If
    Else
        KeyAscii = 0
    End If
End Sub





Private Sub Combo4_GotFocus()
    Call Foco(Combo4)
End Sub


Private Sub Combo4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BCombo(Me, Combo4, "Cuentas Contables", "Descripcion", "Codigo", 2, "", Ctas)
        If Combo4.Tag <> "" Then Text9.SetFocus
    End If
End Sub


Private Sub Combo6_GotFocus()
    Call Foco(Combo6)
End Sub


Private Sub Combo6_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Fil = "CLASE <> 'XC' and CLASE <> 'XP' and CLASE <> 'RGC' and CLASE <> 'RGP'"
        Call BCombo(Me, Combo6, "Carteras", "Descripcion", "Codigo", 2, Format$(Fil), Cart)
        If Combo6.Tag <> "" Then
            'Cart.Index = "Codigo"
            'Cart.Seek "=", Combo6.Tag
            'If Not Cart.NoMatch Then
                Combo4.Text = Cart("Cta-Contable")
                Combo4.Tag = Cart("Cta-Contable")
            'End If
            Text9 = Format(Val(FloatText2) - Val(FloatText1), "Fixed")
            Text10.SetFocus
        End If
    End If
End Sub


Private Sub Command1_Click()
    Nro = InputBox("Ingrese Nº de Orden de Pago", "Búsqueda de Ordenes")
    If Not IsNumeric(Nro) Then Exit Sub
    If Val(Nro) > 0 Then Call TraigoxNro(Nro)
End Sub
Private Sub Command3D1_Click()
'    On Error GoTo ErrorHandler
    'DB.BeginTrans
    If Alta = True Then     'Registrar Pago
        EncontroVal = 0
        Call ValidoDatos
        If EncontroVal = 0 Then Call Grabo
    Else    'Borrar Pago
        puede1 = "NO"
        puede2 = "NO"
        borra1 = "NO"
        borra2 = "NO"
        Mov.Index = "Tipo+Nro"
        Mov.Seek "=", "PVAR", IntText1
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
                    Call Borro
                    MsgBox "El pago ha sido borrado", 64, "ELIMINACION OK"
                    Call Command3D2_Click
                End If
            End If
        End If
    End If
    'DB.CommitTrans
    Exit Sub

ErrorHandler:
    MsgBox "Operación Anulada", 16
    DB.Rollback
    Call Command3D2_Click
    Exit Sub
End Sub

Private Sub Command3D2_Click()
    Call Limpio
    IntText1.SetFocus
End Sub

Private Sub Command3D5_Click()
    Frame3D2.Visible = True
    If Val(FloatText2) = 0 Then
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
                Call BorroFechaL(DateText1)
            Else
                Text6.SetFocus
            End If
        End If
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub DateText2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText2 = "__/__/____" Then
            Combo4.SetFocus
        Else
            If IsDate(DateText2) Then
                Combo4.SetFocus
            Else
                Call BorroFechaL(DateText2)
            End If
        End If
    End If
End Sub



Private Sub DBGrid2_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    Call LeoDatosM(ByVal RowBuf, StartLocation, ByVal ReadPriorRows, Matriz2, ByVal mFils2)
End Sub


Private Sub DBGrid3_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    Call LeoDatosM(ByVal RowBuf, StartLocation, ByVal ReadPriorRows, Matriz3, ByVal mFils3)
End Sub


Private Sub Form_Activate()
    IntText1.SetFocus
End Sub

Private Sub Form_Load()
    Call CentraForm(Me)
    Set Prov = DB.OpenRecordset("Proveedores")
    Set Fact = DB.OpenRecordset("Facturas Prv")
    Set ContP = DB.OpenRecordset("Contador Pagos")
    Set ContF = DB.OpenRecordset("Contador Fact Prv")
    Set Ctas = DB.OpenRecordset("Cuentas Contables")
    Set Cart = DB.OpenRecordset("Carteras")
    Set CtaCte = DB.OpenRecordset("Cta Cte Prv")
    Set Mov = DB.OpenRecordset("Movimientos")
    Set ItMov = DB.OpenRecordset("Movimientos Items")

    Fil = "CLASE <> 'XC' and CLASE <> 'XP' and CLASE <> 'RGC' and CLASE <> 'RGP'"
    Call LlenoF("Carteras", Combo6, "Descripcion", Format$(Fil))
    Call Lleno(Ctas, Combo4, "Codigo")
    Combo1.AddItem "FAP": Combo1.AddItem "NCP": Combo1.AddItem "NDP"
    Call Limpio
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Erase Matriz3
    Erase Matriz2
End Sub


Private Sub LlenoGrid3()
    mFils3 = -1
    mCols3 = 8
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
            Matriz3(5, F) = Format(Snp("Cancelado"), "Fixed")
            If F <> mFils3 - 1 Then Snp.MoveNext
        Next F
    End If
    DBGrid3.Refresh
End Sub

Private Sub LlenoGrid2()
    mFils2 = -1
    mCols2 = 9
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
            Matriz2(6, F) = SnpVal("Cuentas Contables.Descripcion")
            Matriz2(7, F) = SnpVal("Cta-Contable")
            Matriz2(8, F) = Format(SnpVal("Creditos"), "Fixed")
            If F <> mFils2 - 1 Then SnpVal.MoveNext
        Next F
    End If
    DBGrid2.Refresh
End Sub

Private Sub Grabo()
    'Alta
    ContP.MoveFirst
    ContP.Edit
    Cont = ContP("Ultimo")
    ContP("Ultimo") = Cont + 1
    ContP.Update
    Cont = ContP("Ultimo")
    IntText1 = Cont
    '-----------------------------------------------------------
    'Movimientos
    Call GraboMov
    'Cta. Cte.
    Call GraboCC
    '-----------------------------------------------------------
    MsgBox "PAGO Nº : " & Trim(IntText1), 64, "GRABACION OK"
    Call Command3D2_Click
End Sub

Private Sub GraboCC()
    'Actualizo CTA CTE de cada comprobante
    For k = 0 To mFils3 - 1
        If Val(Matriz3(5, k)) <> 0 Then
            Deu = Trim(Matriz3(1, k))
            Docu = Trim(Matriz3(2, k))
            CtaCte.Index = "Deuda+Doc"
            CtaCte.Seek "=", Deu, Docu
            If Not CtaCte.NoMatch Then
                'Actualizo saldo
                CtaCte.Edit
                Sdo = CtaCte("Saldo")
                Sdo = Sdo - Val(Matriz3(5, k))
                CtaCte("Saldo") = Sdo
                CtaCte.Update
                'Registro pago
                CtaCte.AddNew
                CtaCte("Nro-Deuda") = Matriz3(1, k)
                CtaCte("Proveedor") = Text6.Tag
                CtaCte("Nro-Pago") = IntText1
                CtaCte("Referencia") = Trim(Text3)
                CtaCte("Fecha") = DateText1
                CtaCte("Importe") = Val(Matriz3(5, k)) * (-1)   '???????????????
                CtaCte("Saldo") = 0
                CtaCte("Doc") = "RE"
                CtaCte.Update
            End If
        End If
    Next k
    'Grabo importe neto del Recibo
    CtaCte.AddNew
    CtaCte("Proveedor") = Text6.Tag
    CtaCte("Nro-Pago") = IntText1
    CtaCte("Referencia") = Trim(Text3)
    CtaCte("Fecha") = DateText1
    CtaCte("Debitos") = Val(FloatText2)
    CtaCte("Importe") = 0
    CtaCte("Saldo") = 0
    CtaCte("Doc") = "RE"
    CtaCte.Update
End Sub

Private Sub GraboMov()
    '-------------- Cabecera
    Mov.AddNew
    Mov("Tipo") = "PVAR"
    Mov("Numero") = IntText1
    Mov("Fecha") = DateText1
 '   Mov("Proveedor")
    Mov("Razon-Social") = Text6
    Mov("Detalle") = Trim(Text1.Text)
    Mov("Nro-OP") = Trim(Text3.Text)
    Mov("Neto") = FloatText2.Text
    Mov.Update
    '-------------- Items
    For i = 0 To mFils3 - 1
        If Val(Matriz3(7, i)) <> 0 Then
            ItMov.AddNew
            ItMov("Tipo") = "PVAR"
            ItMov("Numero") = IntText1
            Cl = ""
            Ba = ""
            Ct = ""
            Cart.Index = "Descripcion"
            Cart.Seek "=", Matriz3(1, i)
            If Not Cart.NoMatch Then
                ItMov("Cartera") = Cart("Codigo")
                Cl = Cart("Clase")
                Ba = Cart("Banco")
                Ct = Cart("Cta-Contable")
            End If
            ItMov("Clase") = Cl
            ItMov("Banco") = Ba
            ItMov("Cta-Contable") = Ct
            'ItMov("Nro-Int") = Matriz3(1, i) ???????????????
            If Matriz3(3, i) <> "" Then ItMov("Comprobante") = Matriz3(3, i)
            ItMov("Fecha") = DateText1
            Deb = 0
            Cred = 0
            If Matriz3(2, i) = "FAP" Or Matriz3(2, i) = "NDP" Then
                Cred = Matriz3(5, i)
                Deb = 0
            End If
            If Matriz3(2, i) = "NCP" Or Matriz3(2, i) = "ACP" Then
                Cred = 0
                Deb = Matriz3(5, i)
            End If
            ItMov("Razon-Social") = Matriz3(4, i)
            ItMov("Debitos") = Deb
            ItMov("Creditos") = Cred
            ItMov("Importe") = Cred - Deb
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
        ItMov("Tipo") = "PVAR"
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
        If Cl = "C" Or Cl = "O" Then
            UltVD = UltVD + 1
            ItMov("Nro-Int") = UltVD
        End If
        ItMov("Comprobante") = Matriz2(3, i)
        ItMov("Det-Banco") = Matriz2(4, i)
        ItMov("Fecha") = DateText1
        ItMov("Fecha-Vto") = Matriz2(5, i)
        ItMov("Creditos") = Matriz2(8, i)
        ItMov("Importe") = Matriz2(8, i)
        If Cl = "C" Or Cl = "O" Then ItMov("Saldo") = Matriz2(8, i)
        ItMov("Cta-Contable") = Matriz2(7, i)
        ItMov.Update
    Next i
    ContF.Edit
    ContF("Ultimo") = UltVD
    ContF.Update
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
            Mov.Seek "=", "PVAR", IntText1
            If Mov.NoMatch Then     'Alta
                Alta = True
                Command3D1.Caption = "&Registrar Pago"
                Command3D5.Enabled = True
                DateText1 = Date
                DateText1.SetFocus
            Else        'Consulta / Modificación
                Alta = False
                Command3D1.Caption = "&Borrar Pago"
                Call TraigoDatos
                Command3D2.SetFocus
            End If
            IntText1.Locked = True
        End If
    End If
End Sub


Private Sub Limpio()
    mFils2 = -1
    mCols2 = 9
    Erase Matriz2
    DBGrid2.Refresh
    Text1.Text = ""
    Text3.Text = ""
    Text6.Text = ""
    Call BorroFechaL(DateText1)
    IntText1.Text = 0: IntText1.Locked = False
    FloatText1.Text = "0.00"
    FloatText2.Text = "0.00"
    Frame3D1.Visible = False
    Frame3D2.Visible = False
    Command3D1.Enabled = False
    Command1.Enabled = True
    Alta = False
    '-----------
    mFils3 = -1
    mCols3 = 8
    Erase Matriz3
    DBGrid3.Refresh
    Call LimpioIt
    Call LimpioVal
    AgrBut.Enabled = False
    AgrBut2.Enabled = False
    BorBut.Enabled = False
    BorBut2.Enabled = False
    Frame1.Visible = False
    Frame2.Visible = False
End Sub

Private Sub MeFijo()
    If Val(FloatText1) = Val(FloatText2) Then
        Command3D1.Enabled = True
        Text3.SetFocus
    Else
        Command3D1.Enabled = False
        AgrBut2.SetFocus
    End If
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
        If IsNumeric(Text12) Then
            If Val(Text12) = 0 Then
                Text12 = ""
                Exit Sub
            End If
            X = Val(Text12)       'X = #
            fff = -1
            For k = 0 To mFils2 - 1
                If Val(Matriz2(0, k)) = X Then
                    fff = k
                    Impor = Val(Matriz2(8, k))
                    Exit For
                End If
            Next k
            If fff >= 0 Then
                FloatText1 = Format(Val(FloatText1) - Impor, "Fixed")
                Call BorroFilaM(DBGrid2, ByVal fff, Matriz2, mFils2, mCols2)
                Call Renumero2
            End If
            Call LimpioVal
            Frame1.Visible = False
            Call MeFijo
        Else
            Text12 = ""
        End If
    End If
End Sub


Private Sub Text3_KeyPress(KeyAscii As Integer)
    If Alta Then
        If KeyAscii = 13 Then
            KeyAscii = 0
            If Text3.Text <> "" Then
                Text3.Text = UCase$(Text3.Text)
                Text1.SetFocus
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
    If Mov("XXXXXXX") <> "" Then Text6 = Mov("xxxxxx")
    If Mov("Nro-OP") <> "" Then Text3 = Mov("Nro-OP")
    If Mov("Detalle") <> "" Then Text1 = Mov("Detalle")
    If Mov("Neto") <> "" Then
        FloatText2 = Format(Mov("Neto"), "Fixed")
        FloatText1 = Format(Mov("Neto"), "Fixed")
    End If
    '---------------------------
    Frame3D1.Visible = True
    Command3D1.Enabled = True
    Command3D5.Enabled = False
   ' Call LlenoGrid1
    Call LlenoGrid3
    Call LlenoGrid2
    Frame3D2.Visible = True
End Sub

Private Sub ValidoDatos()
    If Not IsDate(DateText1) Then
        EncontroVal = 1
        DateText1.SetFocus
        Exit Sub
    End If
    If Text6 = "" Then
        EncontroVal = 1
        Text6.Text = ""
        Text6.SetFocus
        Exit Sub
    End If
    'Si no ingresó nada
    If mFils3 <= 0 Then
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
                    FloatText2 = Format(Val(FloatText2) - Val(Text5), "Fixed")
                    Call BorroFilaM(DBGrid3, ByVal fff, Matriz3, mFils3, mCols3)
                    Call Renumero
                End If
            End If
            Call LimpioIt
            Frame2.Visible = False
            AgrBut.SetFocus
        Else
            Text4 = ""
        End If
    End If
End Sub


Private Sub Text5_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text5) Then
            EncontroVal = 0
            Call ValidoIt
            If EncontroVal = 0 Then
                'Agrego línea
                If mFils3 < 0 Then mFils3 = 0
                mFils3 = mFils3 + 1
                ReDim Preserve Matriz3(mCols3, mFils3)
                '-------------------------------------
                Matriz3(0, mFils3 - 1) = mFils3
                Matriz3(1, mFils3 - 1) = Combo1.Text & " " & Text2
                If IsDate(DateText3) Then Matriz3(2, mFils3 - 1) = DateText3
                Matriz3(3, mFils3 - 1) = Text7
                Matriz3(4, mFils3 - 1) = Text13
                If IsDate(DateText4) Then Matriz3(5, mFils3 - 1) = DateText4
                Matriz3(6, mFils3 - 1) = Text8
                Matriz3(7, mFils3 - 1) = Text5
                '-------------------------------------
                DBGrid3.Refresh
                FloatText2 = Format(Val(FloatText2) + Val(Text5), "Fixed")
                Call LimpioIt
                AgrBut.SetFocus
            End If
        Else
            Text5 = ""
        End If
    End If
End Sub


Private Sub Text7_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text13.SetFocus
    End If
End Sub


Private Sub Text8_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text5.SetFocus
    End If
End Sub


Private Sub Text9_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text9) Then
            EncontroVal = 0
            Call ValidoVal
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
                Matriz2(6, mFils2 - 1) = Combo4.Text
                Matriz2(7, mFils2 - 1) = Combo4.Tag
                Matriz2(8, mFils2 - 1) = Text9
                DBGrid2.Refresh
                '---------------
                FloatText1 = Format(Val(FloatText1) + Val(Text9), "Fixed")
                Call LimpioVal
                Call MeFijo
            End If
        Else
            Text9 = ""
        End If
    End If
End Sub


