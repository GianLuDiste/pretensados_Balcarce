VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form Cobranzas 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cobranzas"
   ClientHeight    =   7560
   ClientLeft      =   30
   ClientTop       =   330
   ClientWidth     =   12675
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
   Icon            =   "cobranza.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7560
   ScaleWidth      =   12675
   StartUpPosition =   2  'CenterScreen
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
      Left            =   4440
      Sorted          =   -1  'True
      TabIndex        =   2
      Text            =   "Combo12"
      Top             =   150
      Width           =   7095
   End
   Begin VB.CheckBox Check3 
      Caption         =   "Movimiento Interno"
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   6840
      TabIndex        =   62
      Top             =   0
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.Frame Frame2 
      Caption         =   " Importes Retención "
      Height          =   1935
      Left            =   2760
      TabIndex        =   54
      Top             =   3480
      Width           =   2895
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
         TabIndex        =   58
         Text            =   "0.00"
         ToolTipText     =   "Importe retención"
         Top             =   1440
         Width           =   1515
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
         Left            =   1080
         TabIndex        =   55
         Text            =   "0.00"
         ToolTipText     =   "Importe retención"
         Top             =   360
         Width           =   1515
      End
      Begin VB.TextBox Text8 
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
         TabIndex        =   56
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
         TabIndex        =   57
         Text            =   "0.00"
         ToolTipText     =   "Importe retención"
         Top             =   1080
         Width           =   1515
      End
      Begin VB.Label Label20 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "S.U.S.S."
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
         TabIndex        =   63
         Top             =   1440
         Width           =   615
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
         TabIndex        =   61
         Top             =   360
         Width           =   765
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
         TabIndex        =   60
         Top             =   720
         Width           =   765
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
         TabIndex        =   59
         Top             =   1080
         Width           =   390
      End
   End
   Begin VB.Frame Frame3D2 
      Height          =   3135
      Left            =   120
      TabIndex        =   30
      Top             =   4320
      Width           =   12450
      Begin VB.TextBox Text15 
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
         Left            =   8040
         MaxLength       =   18
         TabIndex        =   20
         Text            =   "Text15"
         Top             =   2040
         Width           =   2535
      End
      Begin VB.Frame Frame1 
         Height          =   855
         Left            =   11040
         TabIndex        =   47
         Top             =   840
         Visible         =   0   'False
         Width           =   1095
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
            TabIndex        =   48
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
            TabIndex        =   49
            Top             =   360
            Width           =   105
         End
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
         Left            =   11640
         Picture         =   "cobranza.frx":57E2
         Style           =   1  'Graphical
         TabIndex        =   13
         ToolTipText     =   "Borrar"
         Top             =   360
         Width           =   495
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
         Left            =   11040
         Picture         =   "cobranza.frx":5D6C
         Style           =   1  'Graphical
         TabIndex        =   12
         ToolTipText     =   "Agregar"
         Top             =   360
         Width           =   495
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
         Left            =   10680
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
         Left            =   4560
         MaxLength       =   18
         TabIndex        =   18
         Text            =   "Text11"
         Top             =   2040
         Width           =   2295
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
         Left            =   3240
         TabIndex        =   17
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
         TabIndex        =   16
         Text            =   "Combo6"
         Top             =   2040
         Width           =   3015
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
         Left            =   3960
         MaxLength       =   100
         TabIndex        =   23
         Text            =   "Text1"
         Top             =   2640
         Width           =   5415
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
         Left            =   10920
         Picture         =   "cobranza.frx":62F6
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   960
         Width           =   1335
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
         MaxLength       =   15
         TabIndex        =   22
         Text            =   "Text3"
         Top             =   2640
         Width           =   1815
      End
      Begin VB.TextBox FloatText1 
         Alignment       =   1  'Right Justify
         ForeColor       =   &H000000C0&
         Height          =   285
         Left            =   10680
         Locked          =   -1  'True
         TabIndex        =   15
         TabStop         =   0   'False
         Text            =   "0.00"
         Top             =   2640
         Width           =   1455
      End
      Begin MSDBGrid.DBGrid DBGrid2 
         Height          =   1215
         Left            =   120
         OleObjectBlob   =   "cobranza.frx":6834
         TabIndex        =   24
         Top             =   480
         Width           =   10575
      End
      Begin MSMask.MaskEdBox DateText2 
         Height          =   300
         Left            =   6960
         TabIndex        =   19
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
      Begin VB.Line Line4 
         BorderColor     =   &H00808080&
         X1              =   120
         X2              =   12250
         Y1              =   2520
         Y2              =   2520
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
         Left            =   9600
         TabIndex        =   50
         Top             =   2640
         Width           =   930
      End
      Begin VB.Line Line2 
         BorderColor     =   &H00FFFFFF&
         X1              =   120
         X2              =   12250
         Y1              =   2505
         Y2              =   2505
      End
      Begin VB.Label Label14 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Titular"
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
         Left            =   8040
         TabIndex        =   46
         Top             =   1800
         Width           =   435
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
         Left            =   10680
         TabIndex        =   45
         Top             =   1800
         Width           =   660
      End
      Begin VB.Label Label24 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha Vto."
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
         Left            =   6960
         TabIndex        =   44
         Top             =   1800
         Width           =   780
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
         Left            =   4560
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
         Left            =   3240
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
         Left            =   120
         TabIndex        =   41
         Top             =   1800
         Width           =   510
      End
      Begin VB.Label Label12 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "VALORES RECIBIDOS"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   40
         Top             =   240
         Width           =   10575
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
         Left            =   3240
         TabIndex        =   27
         Top             =   2640
         Width           =   495
      End
      Begin VB.Label Label5 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Recibo Nº"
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
         TabIndex        =   29
         Top             =   2640
         Width           =   735
      End
   End
   Begin VB.Frame Frame3D1 
      Height          =   3735
      Left            =   120
      TabIndex        =   28
      Top             =   600
      Visible         =   0   'False
      Width           =   12405
      Begin VB.TextBox Text6 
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
         Left            =   2280
         Locked          =   -1  'True
         TabIndex        =   10
         Text            =   "0.00"
         ToolTipText     =   "Importe retención"
         Top             =   3120
         Width           =   1515
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
         ForeColor       =   &H00008000&
         Height          =   285
         Left            =   5040
         Locked          =   -1  'True
         TabIndex        =   51
         TabStop         =   0   'False
         Text            =   "0.00"
         Top             =   2280
         Width           =   1290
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
         Left            =   5400
         Picture         =   "cobranza.frx":7D7F
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "OK"
         Top             =   1440
         Width           =   735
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
         Left            =   5400
         Picture         =   "cobranza.frx":8309
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Borrar"
         Top             =   960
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
         Left            =   5400
         Picture         =   "cobranza.frx":8893
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "Agregar"
         Top             =   480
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
         Left            =   3120
         TabIndex        =   8
         Text            =   "0.00"
         Top             =   2280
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
         Left            =   960
         TabIndex        =   7
         Text            =   "0"
         Top             =   2280
         Width           =   615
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
         Left            =   360
         TabIndex        =   9
         Text            =   "0.00"
         ToolTipText     =   "Importe cobrado a cuenta"
         Top             =   3120
         Width           =   1515
      End
      Begin VB.TextBox FloatText2 
         Alignment       =   1  'Right Justify
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   5040
         Locked          =   -1  'True
         TabIndex        =   11
         TabStop         =   0   'False
         Text            =   "0.00"
         Top             =   3120
         Width           =   1290
      End
      Begin MSDBGrid.DBGrid DBGrid3 
         Height          =   1575
         Left            =   120
         OleObjectBlob   =   "cobranza.frx":8E1D
         TabIndex        =   35
         Top             =   480
         Width           =   4965
      End
      Begin MSDBGrid.DBGrid DBGrid1 
         Height          =   3135
         Left            =   6480
         OleObjectBlob   =   "cobranza.frx":9E80
         TabIndex        =   38
         TabStop         =   0   'False
         Top             =   480
         Width           =   5685
      End
      Begin VB.Line Line3 
         BorderColor     =   &H00808080&
         X1              =   120
         X2              =   6360
         Y1              =   2680
         Y2              =   2680
      End
      Begin VB.Label Label10 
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
         Left            =   2640
         TabIndex        =   53
         Top             =   2880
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
         Left            =   5235
         TabIndex        =   52
         Top             =   2040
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
         Left            =   6480
         TabIndex        =   39
         Top             =   240
         Width           =   5685
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00FFFFFF&
         X1              =   120
         X2              =   6360
         Y1              =   2670
         Y2              =   2670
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
         Left            =   2400
         TabIndex        =   37
         Top             =   2280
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
         Left            =   720
         TabIndex        =   36
         Top             =   2280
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
         TabIndex        =   34
         Top             =   240
         Width           =   4965
      End
      Begin VB.Label Label26 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Neto Cobrado"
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
         Left            =   5160
         TabIndex        =   32
         Top             =   2880
         Width           =   1020
      End
      Begin VB.Label Label25 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Cobrado A cuenta"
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
         TabIndex        =   31
         Top             =   2880
         Width           =   1290
      End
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
      Left            =   11640
      Picture         =   "cobranza.frx":AEE3
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   120
      Width           =   855
   End
   Begin VB.TextBox IntText1 
      Alignment       =   1  'Right Justify
      ForeColor       =   &H000000FF&
      Height          =   285
      Left            =   1080
      TabIndex        =   0
      Text            =   "0"
      Top             =   150
      Width           =   855
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   2640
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
      Left            =   3840
      TabIndex        =   33
      Top             =   150
      Width           =   480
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
      Left            =   2040
      TabIndex        =   26
      Top             =   150
      Width           =   450
   End
   Begin VB.Label Label31 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Cobranza Nº"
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
      TabIndex        =   25
      Top             =   150
      Width           =   900
   End
End
Attribute VB_Name = "Cobranzas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Clte As Recordset
Dim qCC As QueryDef
Dim CtaCte As Recordset
Dim ContM As Recordset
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

Dim puede1 As String
Dim puede2 As String
Dim borra1 As String
Dim borra2 As String
Dim Alta As Integer
Dim ContAC As Long
Dim Antes As Double

Dim Permiso As String
Private Sub Borro()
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
    'Borro Recibos
    DB.Execute "Delete from [CTA CTE] where DOC = 'RE' and [NRO-PAGO] = " & IntText1
    'Borro ACC y NC
    If borra1 = "SI" Then
        DB.Execute "Delete * from [CTA CTE] where [NRO-DEUDA] = " & Mov("Nro-a-Cta") & " and DOC = 'ACC'"
    End If
    If borra2 = "SI" Then
        DB.Execute "Delete * from [CTA CTE] where [NRO-DEUDA] = " & Mov("Nro-NC") & " and DOC = 'NC'"
    End If
    'Borro Movimientos
    DB.Execute "Delete * from MOVIMIENTOS where TIPO = 'COBR' and NUMERO = " & IntText1
    DB.Execute "Delete * from [MOVIMIENTOS ITEMS] where TIPO = 'COBR' and NUMERO = " & IntText1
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

Private Sub LimpioVal()
    Combo6.Text = "": Combo6.Tag = ""
    Text10.Text = ""
    Text11.Text = ""
    Text15.Text = ""
    BorroFechaL DateText2
    Text9.Text = ADecimal(gbSepDec, 0)
    Combo6.Enabled = False
    Text10.Enabled = False
    Text11.Enabled = False
    Text15.Enabled = False
    DateText2.Enabled = False
    Text9.Enabled = False
    AgrBut2.Enabled = True
    BorBut2.Enabled = True
End Sub


Private Sub Renumero2()
    For i = 0 To mFils2 - 1
        Matriz2(0, i) = i + 1
    Next i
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
    Text15.Enabled = True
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
    Text12.Text = ""
    Frame1.Visible = True
    Text12.SetFocus
End Sub








Private Sub Combo12_GotFocus()
    Foco Combo12
End Sub

Private Sub Combo12_KeyPress(KeyAscii As Integer)
    If Alta Then
        If KeyAscii = 13 Then
            BCombo Me, Combo12, "Clientes", "Razon-Social", "Codigo", 2, "", Clte
            If Combo12.Tag <> "" Then
                TraigoPdtes
                
                If Clte("Mov_Int") = "S" Then
                    Check3.Value = 1
                Else
                    Check3.Value = 0
                End If
                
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
        Fil = "CLASE = 'V' or CLASE = 'D' or CLASE = 'E'"
        BCombo Me, Combo6, "Carteras", "Descripcion", "Codigo", 2, Format$(Fil), Cart
        If Combo6.Tag <> "" Then
            'Esto es por la retención. Está bien???????
            Text9 = Format(CDbl(FloatText2) - CDbl(FloatText1) - CDbl(Text6), "Fixed")
            Text10.SetFocus
        End If
    End If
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
        If EncontroVal = 0 Then Grabo
    Else    'Borrar Pago
        If InStr(Permiso, "B") = 0 Then
            MsgBox "No tiene autorización para dar de Baja", vbCritical
            Exit Sub
        End If
    
        puede1 = "NO"
        puede2 = "NO"
        borra1 = "NO"
        borra2 = "NO"
        Mov.Index = "Tipo+Nro"
        Mov.Seek "=", "COBR", IntText1
        If Not Mov.NoMatch Then
            If Mov("Nro-a-Cta") <> "" Then
                If Mov("Nro-a-Cta") <> 0 Then
                    CtaCte.Index = "Deuda+Doc"
                    CtaCte.Seek "=", Mov("Nro-A-Cta"), "ACC"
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
                    Borro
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
    Limpio
    IntText1.SetFocus
End Sub

Private Sub Command3D5_Click()
    Frame3D2.Visible = True
    If CDbl(FloatText2) = 0 Then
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
            Text15.SetFocus
        Else
            If IsDate(DateText2) Then
                Text15.SetFocus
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


Private Sub FloatText4_GotFocus()
    Antes = CDbl(FloatText4)
End Sub

Private Sub FloatText4_KeyPress(KeyAscii As Integer)
    If Alta Then
        If KeyAscii = 13 Then
            If IsNumeric(FloatText4) Then
                FloatText4.Text = ADecimal(gbSepDec, FloatText4.Text)
                'Resto por si ya había ingresado
                FloatText2 = Format(CDbl(FloatText2) - Antes + CDbl(FloatText4), "Fixed")
                Command3D5.SetFocus
            Else
                FloatText4 = ADecimal(gbSepDec, 0)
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
    Else
        IntText1.SetFocus
    End If
End Sub

Private Sub Form_Load()
    Set Clte = DB.OpenRecordset("Clientes")
    Set Fact = DB.OpenRecordset("Facturas")
    Set ContM = DB.OpenRecordset("Contador Mov")
    Set ContF = DB.OpenRecordset("Contador Facturas")
    Set Cart = DB.OpenRecordset("Carteras")
    Set CtaCte = DB.OpenRecordset("Cta Cte")
    Set Mov = DB.OpenRecordset("Movimientos")
    Set ItMov = DB.OpenRecordset("Movimientos Items")

  '  Fil = "CLASE <> 'XC' and CLASE <> 'XP' and CLASE <> 'RGC' and CLASE <> 'RGP'"
    Fil = "CLASE = 'V' or CLASE = 'D' or CLASE = 'E' or CLASE = 'I'"
    LlenoF "Carteras", Combo6, "Descripcion", Format$(Fil)
    Limpio
    
    Permiso = qPermisos(ByVal gbNivel, "FAC10")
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
    xCons = "Comprobantes Pdtes"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Clte = Combo12.Tag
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
            Matriz1(5, F) = Format(Snp("Saldo"), "Fixed")
            Text2 = CDbl(Text2) + CDbl(Snp("Saldo"))
            If F <> mFils1 - 1 Then Snp.MoveNext
        Next F
    End If
    Text2 = Format(Text2, "Fixed")
    DBGrid1.Refresh
End Sub

Private Sub LlenoGrid3()
    mFils3 = -1
    mCols3 = 6
    Erase Matriz3
    Set Snp = Nothing
    xCons = "Comprobantes Cancelados"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Pago = IntText1
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils3 = Snp.RecordCount
        ReDim Matriz3(mCols3, mFils3)
        For F = 0 To mFils3 - 1
            Matriz3(0, F) = F + 1
            Matriz3(1, F) = Snp("Registros del Pago.Nro-Deuda")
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
    xCons = "Valores del Pago"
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
            Matriz2(6, F) = SnpVal("Titular")
            Matriz2(8, F) = Format(SnpVal("Debitos"), "Fixed")
            If F <> mFils2 - 1 Then SnpVal.MoveNext
        Next F
    End If
    DBGrid2.Refresh
End Sub

Private Sub Grabo()
    'Alta
    ContM.MoveFirst
    ContM.Edit
    Cont = ContM("Ultimo")
    ContM("Ultimo") = Cont + 1
    ContM.Update
    Cont = ContM("Ultimo")
    IntText1 = Cont
    '-----------------------------------------------------------
    'Pago a cuenta
    If CDbl(FloatText4) <> 0 Then GraboAC
    'Movimientos
    GraboMov
    'Cta. Cte.
    GraboCC
    '-----------------------------------------------------------
    MsgBox "COBRANZA Nº : " & Trim(IntText1), 64, "GRABACION OK"
    Command3D2_Click
End Sub

Private Sub GraboAC()
    'Miro último # Deuda
    ContF.MoveFirst
    ContF.Edit
    ContAC = ContF("Ultimo")
    ContF("Ultimo") = ContAC + 1
    ContF.Update
    ContAC = ContF("Ultimo")
    
    'Grabo registro A Cuenta
    CtaCte.AddNew
    CtaCte("Nro-Deuda") = ContAC
    CtaCte("Cliente") = Combo12.Tag
    CtaCte("Fecha") = DateText1
    CtaCte("Creditos") = CDbl(FloatText4)
    CtaCte("Importe") = CDbl(FloatText4) * (-1)
    CtaCte("Saldo") = CDbl(FloatText4) * (-1)
    CtaCte("Doc") = "ACC"
    CtaCte("Mov_Int") = IIf(Check3.Value = 0, "N", "S")
    CtaCte.Update
End Sub

Private Sub GraboCC()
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
                CtaCte("Saldo") = Format(Sdo, "Fixed")
                CtaCte.Update
                'Registro pago
                CtaCte.AddNew
                CtaCte("Nro-Deuda") = Matriz3(1, k)
                CtaCte("Cliente") = Combo12.Tag
                CtaCte("Nro-Pago") = IntText1
                CtaCte("Referencia") = Trim(Text3)
                CtaCte("Fecha") = DateText1
                CtaCte("Creditos") = 0
                CtaCte("Importe") = CDbl(Matriz3(5, k)) * (-1)
                CtaCte("Saldo") = 0
                CtaCte("Doc") = "RE"
                CtaCte("Mov_Int") = MInt
                CtaCte.Update
            End If
        End If
    Next k
    'Grabo importe neto del Recibo
    CtaCte.AddNew
    CtaCte("Cliente") = Combo12.Tag
    CtaCte("Nro-Pago") = IntText1
    CtaCte("Referencia") = Trim(Text3)
    CtaCte("Fecha") = DateText1
    CtaCte("Creditos") = CDbl(FloatText2) - CDbl(FloatText4)
    CtaCte("Importe") = 0
    CtaCte("Saldo") = 0
    CtaCte("Doc") = "RE"
    CtaCte("Mov_Int") = IIf(Check3.Value = 0, "N", "S")
    CtaCte.Update
End Sub

Private Sub GraboMov()
    '-------------- Cabecera
    Mov.AddNew
    Mov("Tipo") = "COBR"
    Mov("Numero") = IntText1
    Mov("Fecha") = DateText1
    Mov("Cliente") = Combo12.Tag
    Mov("Detalle") = Trim(Text1.Text)
    Mov("Recibo") = Trim(Text3.Text)
    Mov("Neto") = FloatText2.Text
    If CDbl(FloatText4) <> 0 Then
        'Grabo el # Deuda del registro A Cta. y el importe
        Mov("Nro-a-Cta") = ContAC
        Mov("Importe-a-Cta") = CDbl(FloatText4)
        Mov("Cuenta-a-Cta") = "1100000"
    End If
    If CDbl(Text6) > 0 Then
        'Grabo el importe retenido
        Mov("Importe-Retenc") = CDbl(Text6)
        Mov("Cuenta-Retenc") = "1100000"
        'Lo nuevo
        Mov("Imp-Ret-IB") = CDbl(Text7)
        Mov("Imp-Ret-Gcias") = CDbl(Text8)
        Mov("Imp-Ret-IVA") = CDbl(Text13)
        Mov("Imp-Ret-SUSS") = CDbl(Text14)
    End If
    Mov.Update
    '-------------- ACC
    If CDbl(FloatText4) <> 0 Then
        ItMov.AddNew
        ItMov("Tipo") = "COBR"
        ItMov("Numero") = IntText1.Text
        Cl = ""
        Ba = ""
        Cart.Index = "Descripcion"
        Cart.Seek "=", "ACC"
        If Not Cart.NoMatch Then
            ItMov("Cartera") = Cart("Codigo")   'ACC
            Cl = Cart("Clase")
            Ba = Cart("Banco")
        End If
        ItMov("Clase") = Cl
        ItMov("Banco") = Ba
        ItMov("Fecha") = DateText1
        ItMov("Creditos") = FloatText4
        ItMov("Importe") = CDbl(FloatText4) * (-1)
        ItMov("Cta-Contable") = "1100000"
        ItMov.Update
    End If
    '-------------- RGC
    If CDbl(Text6) <> 0 Then
        ItMov.AddNew
        ItMov("Tipo") = "COBR"
        ItMov("Numero") = IntText1.Text
        Cl = ""
        Ba = ""
        Cart.Index = "Descripcion"
        Cart.Seek "=", "RGC"
        If Not Cart.NoMatch Then
            ItMov("Cartera") = Cart("Codigo")   'RGC
            Cl = Cart("Clase")
            Ba = Cart("Banco")
        End If
        ItMov("Clase") = Cl
        ItMov("Banco") = IIf(Ba <> "", Ba, 0)
        ItMov("Fecha") = DateText1
        ItMov("Creditos") = CDbl(Text6)
        ItMov("Importe") = CDbl(Text6) * (-1)
        ItMov("Cta-Contable") = "1100000"
        ItMov.Update
    End If
    '-------------- Items
    For i = 0 To mFils3 - 1
        If CDbl(Matriz3(5, i)) <> 0 Then
            ItMov.AddNew
            ItMov("Tipo") = "COBR"
            ItMov("Numero") = IntText1
            Cl = ""
            Ba = ""
            Cart.Index = "Descripcion"
            Cart.Seek "=", Matriz3(2, i)
            If Not Cart.NoMatch Then
                ItMov("Cartera") = Cart("Codigo")
                Cl = Cart("Clase")
                Ba = Cart("Banco")
            End If
            ItMov("Clase") = Cl
            ItMov("Banco") = Ba
            ItMov("Cta-Contable") = "1100000"
            ItMov("Nro-Int") = Matriz3(1, i)
            If Matriz3(3, i) <> "" Then ItMov("Comprobante") = Matriz3(3, i)
            ItMov("Fecha") = DateText1
            Deb = 0
            Cred = 0
            If Matriz3(2, i) = "FA" Or Matriz3(2, i) = "ND" Then
                Deb = Matriz3(5, i)
                Cred = 0
            End If
            If Matriz3(2, i) = "NC" Or Matriz3(2, i) = "ACC" Then
                Deb = 0
                Cred = Matriz3(5, i)
            End If
            ItMov("Debitos") = Deb
            ItMov("Creditos") = Cred
            ItMov("Importe") = Deb - Cred
            If Cl = "V" Or Cl = "D" Then ItMov("Saldo") = Matriz3(5, i)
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
        ItMov("Tipo") = "COBR"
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
        If Cl = "V" Or Cl = "D" Then
            UltVD = UltVD + 1
            ItMov("Nro-Int") = UltVD
        End If
        ItMov("Comprobante") = Matriz2(3, i)
        ItMov("Det-Banco") = Matriz2(4, i)
        ItMov("Fecha") = DateText1
        ItMov("Fecha-Vto") = Matriz2(5, i)
        ItMov("Debitos") = Matriz2(8, i)
        ItMov("Importe") = Matriz2(8, i)
        If Cl = "V" Or Cl = "D" Then ItMov("Saldo") = Matriz2(8, i)
        ItMov("Cta-Contable") = "1100000"
        ItMov.Update
    Next i
    ContF.Edit
    ContF("Ultimo") = UltVD
    ContF.Update
End Sub

Private Sub Imprimo()
    MsgBox "Acá se imprimiría el Recibo"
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
            Mov.Index = "Tipo+Nro"
            Mov.Seek "=", "COBR", IntText1
            If Mov.NoMatch Then     'Alta
                Alta = True
                Command3D1.Caption = "&Registrar Pago"
                Command3D5.Enabled = True
                DateText1 = Date
                DateText1.SetFocus
            Else        'Consulta / Modificación
                Alta = False
                Command3D1.Caption = "&Borrar Pago"
                TraigoDatos
                'ApagoBotones
                Command3D2.SetFocus
            End If
            IntText1.Locked = True
        End If
    End If
End Sub


Private Sub Limpio()
    Text2 = 0
    mFils1 = -1
    mCols1 = 6
    Erase Matriz1
    DBGrid1.Refresh
    mFils2 = -1
    mCols2 = 9
    Erase Matriz2
    DBGrid2.Refresh
    Text1.Text = ""
    Text3.Text = ""
    Text6.Text = ADecimal(gbSepDec, 0)
    Combo12.Clear: Combo12.Text = "": Combo12.Tag = ""
    BorroFechaL DateText1
    IntText1.Text = 0: IntText1.Locked = False
    FloatText1.Text = ADecimal(gbSepDec, 0)
    FloatText2.Text = ADecimal(gbSepDec, 0)
    FloatText4.Text = ADecimal(gbSepDec, 0)
    Frame3D1.Visible = False
    Frame3D2.Visible = False
    Command3D1.Enabled = False
    Alta = False
    '-----------
    Text7 = ADecimal(gbSepDec, 0)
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
    Frame2.Visible = False
    Text7 = ADecimal(gbSepDec, 0)
    Text8 = ADecimal(gbSepDec, 0)
    Text13 = ADecimal(gbSepDec, 0)
    Text14 = ADecimal(gbSepDec, 0)
    Check3.Value = 0
End Sub

Private Sub MeFijo()
    ft1 = Format(CDbl(FloatText1), "Fixed")
    ft26 = Format(CDbl(FloatText2) - CDbl(Text6), "Fixed")
    If ft1 = ft26 Then
        Command3D1.Enabled = True
        Text3.SetFocus
    Else
        Command3D1.Enabled = False
        AgrBut2.SetFocus
    End If
End Sub

Private Sub Label10_Click()
    Frame2.Visible = True
    Text7.SetFocus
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
                FloatText1 = Format(CDbl(FloatText1) - Impor, "Fixed")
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
            If IsNumeric(Text13) Then
                Text13 = ADecimal(gbSepDec, Text13.Text)
                Text14.SetFocus
            Else
                Text13 = ADecimal(gbSepDec, 0)
            End If
        End If
    Else
        KeyAscii = 0
    End If
End Sub


Private Sub Text14_GotFocus()
    SendKeys "{Home}+{End}"
End Sub


Private Sub Text14_KeyPress(KeyAscii As Integer)
    If Alta Then
        If KeyAscii = 13 Then
            If IsNumeric(Text14) Then
                Text14 = ADecimal(gbSepDec, Text14.Text)
                Text6 = Format(CDbl(Text7) + CDbl(Text8) + CDbl(Text13) + CDbl(Text14), "Fixed")
                Frame2.Visible = False
                
                If CDbl(Text6) = 0 Then
                    Command3D5.SetFocus
                Else
                    If CDbl(Text6) > CDbl(FloatText2) Then
                        Text6 = ADecimal(gbSepDec, 0)
                    Else
                        Command3D5.SetFocus
                    End If
                End If
            Else
                Text14 = ADecimal(gbSepDec, 0)
            End If
        End If
    Else
        KeyAscii = 0
    End If

End Sub


Private Sub Text15_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text9.SetFocus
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
    Traigo Me, Clte, "Codigo", Mov("Cliente"), "Razon-Social", Combo12
    If Mov("Cliente") <> "" Then Combo12.Tag = Mov("Cliente")
    If Mov("Planilla") <> "" Then IntText7 = Mov("Planilla")
    If Mov("Recibo") <> "" Then Text3 = Mov("Recibo")
    If Mov("Detalle") <> "" Then Text1 = Mov("Detalle")
    If Mov("Neto") <> "" Then
        FloatText2 = Format(Mov("Neto"), "Fixed")
        FloatText1 = Format(Mov("Neto") - Mov("Importe-Retenc"), "Fixed")
    End If
    If Mov("Importe-a-Cta") <> "" Then FloatText4 = Format(Mov("Importe-a-Cta"), "Fixed")
    If Mov("Importe-Retenc") <> "" Then Text6 = Format(Mov("Importe-Retenc"), "Fixed")
    'Lo nuevo ---
    If Mov("Imp-Ret-IB") <> "" Then Text7 = Format(Mov("Imp-Ret-IB"), "Fixed")
    If Mov("Imp-Ret-Gcias") <> "" Then Text8 = Format(Mov("Imp-Ret-Gcias"), "Fixed")
    If Mov("Imp-Ret-IVA") <> "" Then Text13 = Format(Mov("Imp-Ret-IVA"), "Fixed")
    If Mov("Imp-Ret-SUSS") <> "" Then Text14 = Format(Mov("Imp-Ret-SUSS"), "Fixed")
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
    Valido Me, Clte, "Razon-Social", Combo12.Text, "Codigo", Combo12
    If EncontroVal = 1 Then
        Combo12.Text = ""
        Combo12.SetFocus
        Exit Sub
    End If
    'Si no ingresó nada
    If mFils3 <= 0 And CDbl(FloatText4) = 0 Then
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
                        FloatText2 = Format(CDbl(FloatText2) - CDbl(Text5), "Fixed")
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
            Text5.Text = ADecimal(gbSepDec, Text5.Text)
        
            X = Val(Text4) - 1    '# ítem
            'Chequeo importe
            If Abs(CDbl(Text5)) > Abs(CDbl(Matriz1(5, X))) Then Text5 = Matriz1(5, X)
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
            FloatText2 = Format(CDbl(FloatText2) + CDbl(Text5), "Fixed")
            LimpioIt
            AgrBut.SetFocus
        Else
            Text5 = ADecimal(gbSepDec, 0)
        End If
    End If
End Sub


Private Sub Text6_KeyPress(KeyAscii As Integer)
    If Alta Then
        If KeyAscii = 13 Then
            If IsNumeric(Text6) Then
                Text6.Text = ADecimal(gbSepDec, Text6.Text)
                If CDbl(Text6) = 0 Then
                    Command3D5.SetFocus
                Else
                    If CDbl(Text6) > CDbl(FloatText2) Then
                        Text6 = ADecimal(gbSepDec, 0)
                    Else
                        Command3D5.SetFocus
                    End If
                End If
            Else
                Text6 = ADecimal(gbSepDec, 0)
            End If
        End If
    Else
        KeyAscii = 0
    End If
End Sub


Private Sub Text7_GotFocus()
    SendKeys "{Home}+{End}"
End Sub


Private Sub Text7_KeyPress(KeyAscii As Integer)
    If Alta Then
        If KeyAscii = 13 Then
            If IsNumeric(Text7) Then
                Text7 = ADecimal(gbSepDec, Text7.Text)
                Text8.SetFocus
            Else
                Text7 = ADecimal(gbSepDec, 0)
            End If
        End If
    Else
        KeyAscii = 0
        Frame2.Visible = False
    End If
End Sub


Private Sub Text8_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub Text8_KeyPress(KeyAscii As Integer)
    If Alta Then
        If KeyAscii = 13 Then
            If IsNumeric(Text8) Then
                Text8 = ADecimal(gbSepDec, Text8.Text)
                Text13.SetFocus
            Else
                Text8 = ADecimal(gbSepDec, 0)
            End If
        End If
    Else
        KeyAscii = 0
    End If
End Sub


Private Sub Text9_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text9) Then
            Text9.Text = ADecimal(gbSepDec, Text9.Text)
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
                Matriz2(3, mFils2 - 1) = Text10.Text
                Matriz2(4, mFils2 - 1) = Text11.Text
                If IsDate(DateText2) Then Matriz2(5, mFils2 - 1) = DateText2
                Matriz2(6, mFils2 - 1) = Text15.Text
                Matriz2(8, mFils2 - 1) = Text9.Text
                DBGrid2.Refresh
                '---------------
                FloatText1 = Format(CDbl(FloatText1) + CDbl(Text9), "Fixed")
                LimpioVal
                MeFijo
            End If
        Else
            Text9 = ADecimal(gbSepDec, 0)
        End If
    End If
End Sub


