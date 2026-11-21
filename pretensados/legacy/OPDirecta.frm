VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form OPDirecta 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Orden de Pago directa"
   ClientHeight    =   6735
   ClientLeft      =   30
   ClientTop       =   330
   ClientWidth     =   10290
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
   Icon            =   "OPDirecta.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6735
   ScaleWidth      =   10290
   StartUpPosition =   2  'CenterScreen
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
      Left            =   6240
      Picture         =   "OPDirecta.frx":57E2
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Cancelar las modificaciones"
      Top             =   120
      Width           =   930
   End
   Begin VB.Frame Frame2 
      Caption         =   "   Seleccionar comprobante ...   "
      ForeColor       =   &H00008000&
      Height          =   3375
      Index           =   1
      Left            =   120
      TabIndex        =   46
      Top             =   3240
      Width           =   10050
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
         Left            =   8640
         Picture         =   "OPDirecta.frx":5AEC
         Style           =   1  'Graphical
         TabIndex        =   50
         Top             =   240
         Width           =   1095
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
         Left            =   6120
         TabIndex        =   49
         Text            =   "0"
         Top             =   360
         Width           =   495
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
         Left            =   7080
         Locked          =   -1  'True
         TabIndex        =   48
         Text            =   "0.00"
         Top             =   360
         Width           =   1185
      End
      Begin VB.ComboBox Combo2 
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
         TabIndex        =   47
         Text            =   "Combo2"
         Top             =   360
         Width           =   4575
      End
      Begin MSDBGrid.DBGrid DBGrid4 
         Height          =   1935
         Left            =   240
         OleObjectBlob   =   "OPDirecta.frx":6076
         TabIndex        =   51
         TabStop         =   0   'False
         Top             =   1200
         Width           =   9645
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
         Width           =   9645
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
         Left            =   5880
         TabIndex        =   54
         Top             =   360
         Width           =   105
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
         Left            =   6840
         TabIndex        =   53
         Top             =   360
         Width           =   90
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
         TabIndex        =   52
         Top             =   360
         Width           =   510
      End
   End
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Caption         =   "&Registrar Pago"
      Height          =   495
      Left            =   8160
      Picture         =   "OPDirecta.frx":75A0
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   120
      Width           =   1695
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
      Left            =   7200
      Picture         =   "OPDirecta.frx":DDF2
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Buscar"
      Top             =   120
      Width           =   855
   End
   Begin VB.Frame Frame3D2 
      Height          =   3135
      Left            =   120
      TabIndex        =   30
      Top             =   3480
      Width           =   10050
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
         Left            =   9240
         TabIndex        =   56
         Text            =   "0"
         Top             =   2640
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
         Left            =   840
         MaxLength       =   20
         TabIndex        =   23
         Text            =   "Text3"
         Top             =   2640
         Width           =   1335
      End
      Begin VB.Frame Frame1 
         Height          =   855
         Left            =   9120
         TabIndex        =   41
         Top             =   1680
         Visible         =   0   'False
         Width           =   735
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
            Left            =   120
            TabIndex        =   17
            Text            =   "0"
            Top             =   360
            Width           =   495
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
            TabIndex        =   42
            Top             =   120
            Width           =   105
         End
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
         Left            =   9120
         Picture         =   "OPDirecta.frx":E7F4
         Style           =   1  'Graphical
         TabIndex        =   15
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
         Left            =   9120
         Picture         =   "OPDirecta.frx":ED7E
         Style           =   1  'Graphical
         TabIndex        =   16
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
         Left            =   7800
         TabIndex        =   22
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
         TabIndex        =   20
         Text            =   "Text11"
         Top             =   2040
         Width           =   3015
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
         Left            =   2280
         TabIndex        =   19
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
         TabIndex        =   18
         Text            =   "Combo6"
         Top             =   2040
         Width           =   2052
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
         Left            =   2880
         MaxLength       =   100
         TabIndex        =   24
         Text            =   "Text1"
         Top             =   2640
         Width           =   3735
      End
      Begin VB.TextBox FloatText1 
         Alignment       =   1  'Right Justify
         ForeColor       =   &H000000C0&
         Height          =   285
         Left            =   7800
         Locked          =   -1  'True
         TabIndex        =   25
         TabStop         =   0   'False
         Text            =   "0.00"
         Top             =   2640
         Width           =   1215
      End
      Begin MSDBGrid.DBGrid DBGrid2 
         Height          =   1215
         Left            =   120
         OleObjectBlob   =   "OPDirecta.frx":F308
         TabIndex        =   14
         Top             =   480
         Width           =   8895
      End
      Begin MSMask.MaskEdBox DateText2 
         Height          =   300
         Left            =   6720
         TabIndex        =   21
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
         Caption         =   "Nro. OP"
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
         TabIndex        =   44
         Top             =   2640
         Width           =   570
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
         Left            =   6720
         TabIndex        =   43
         Top             =   2640
         Width           =   930
      End
      Begin VB.Line Line2 
         BorderColor     =   &H00FFFFFF&
         X1              =   120
         X2              =   9000
         Y1              =   2505
         Y2              =   2505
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
         Left            =   8160
         TabIndex        =   40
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
         Left            =   6840
         TabIndex        =   39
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
         Left            =   4680
         TabIndex        =   38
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
         TabIndex        =   37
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
         TabIndex        =   36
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
         TabIndex        =   35
         Top             =   240
         Width           =   8895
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
         Left            =   2280
         TabIndex        =   28
         Top             =   2640
         Width           =   495
      End
   End
   Begin VB.Frame Frame3D1 
      Height          =   2895
      Left            =   120
      TabIndex        =   29
      Top             =   600
      Width           =   10050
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
         Left            =   1920
         Sorted          =   -1  'True
         TabIndex        =   11
         Text            =   "Combo1"
         Top             =   2040
         Width           =   4695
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
         Left            =   1080
         MaxLength       =   50
         TabIndex        =   12
         Text            =   "Text2"
         Top             =   2400
         Width           =   5535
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
         Left            =   9000
         Picture         =   "OPDirecta.frx":104F2
         Style           =   1  'Graphical
         TabIndex        =   8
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
         Left            =   9000
         Picture         =   "OPDirecta.frx":10A7C
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Borrar"
         Top             =   840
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
         Left            =   9000
         Picture         =   "OPDirecta.frx":11006
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "Agregar"
         Top             =   360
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
         Left            =   6840
         TabIndex        =   13
         Text            =   "0.00"
         Top             =   2280
         Width           =   1425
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
         Left            =   480
         TabIndex        =   10
         Text            =   "0"
         Top             =   2040
         Width           =   495
      End
      Begin VB.TextBox FloatText2 
         Alignment       =   1  'Right Justify
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   8760
         Locked          =   -1  'True
         TabIndex        =   9
         TabStop         =   0   'False
         Text            =   "0.00"
         Top             =   2400
         Width           =   1125
      End
      Begin MSDBGrid.DBGrid DBGrid1 
         Height          =   1455
         Left            =   120
         OleObjectBlob   =   "OPDirecta.frx":11590
         TabIndex        =   5
         Top             =   480
         Width           =   8565
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Concepto"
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
         Left            =   1080
         TabIndex        =   45
         Top             =   2040
         Width           =   690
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
         Left            =   6840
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
         Left            =   240
         TabIndex        =   33
         Top             =   2040
         Width           =   105
      End
      Begin VB.Label Label30 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "DETALLE CONCEPTOS ABONADOS"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   32
         Top             =   240
         Width           =   8565
      End
      Begin VB.Label Label26 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Total Pagado $"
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
         Left            =   8760
         TabIndex        =   31
         Top             =   2160
         Width           =   1095
      End
   End
   Begin VB.TextBox IntText1 
      Alignment       =   2  'Center
      ForeColor       =   &H000000FF&
      Height          =   285
      Left            =   2160
      TabIndex        =   0
      Text            =   "0"
      Top             =   120
      Width           =   1215
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   4080
      TabIndex        =   1
      Top             =   120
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
      Left            =   3480
      TabIndex        =   27
      Top             =   150
      Width           =   450
   End
   Begin VB.Label Label31 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Orden de Pago Nº"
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
      TabIndex        =   26
      Top             =   150
      Width           =   1305
   End
End
Attribute VB_Name = "OPDirecta"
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
Dim Cptos As Recordset
Dim Qry As QueryDef
Dim Snp As Recordset
Dim QryVal As QueryDef
Dim SnpVal As Recordset

Dim op As String    'Operación = B:Borra / A:Agrega
Dim mFils1 As Long
Dim mCols1 As Long
Dim Matriz1()

Dim mFils4 As Long
Dim mCols4 As Long
Dim Matriz4()

Dim Alta As Integer

Dim Permiso As String
Private Sub Borrar()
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
            ItMov.Seek "=", "COBR", Trim(Matriz2(7, i))
            If Not ItMov.NoMatch Then
                ItMov.Edit
                ItMov("Saldo") = ItMov("Debitos")
                ItMov.Update
            End If
        End If
    Next i
        
    'Borrar Movimientos
    DB.Execute "Delete * from MOVIMIENTOS where TIPO = 'OPD' and NUMERO = " & IntText1
    DB.Execute "Delete * from [MOVIMIENTOS ITEMS] where TIPO = 'OPD' and NUMERO = " & IntText1
End Sub

Private Sub LimpiarIt()
    Combo1.Text = "": Combo1.Tag = ""
    Text2 = ""
    Text4 = ""
    Text5 = ""
    Text2.Enabled = False
    Combo1.Enabled = False
    Text4.Enabled = False
    Text5.Enabled = False
    AgrBut.Enabled = True
    BorBut.Enabled = True
    op = ""
End Sub

Private Sub LimpiarVal()
    Combo6.Text = "": Combo6.Tag = ""
    Text10 = ""
    Text11 = ""
    BorroFechaL DateText2
    Text9 = ADecimal(gbSepDec, 0)
    Text8.Text = ""
    Combo6.Enabled = False
    Text10.Enabled = False
    Text11.Enabled = False
    DateText2.Enabled = False
    Text9.Enabled = False
    AgrBut2.Enabled = True
    BorBut2.Enabled = True
End Sub


Private Sub Renumero1()
    For i = 0 To mFils1 - 1
        Matriz1(0, i) = i + 1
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
        If Mov("Tipo") <> "OPD" Then
            MsgBox "La OP Nº " & Nro & " no es una orden de pago directa", vbCritical
        Else
            IntText1 = Mov("Numero")
            IntText1_KeyPress 13
        End If
    End If
End Sub

Private Sub ValidarVal()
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
    LimpiarIt
    op = "A"
    Combo1.Enabled = True
    Text2.Enabled = True
    Text5.Enabled = True
    Combo1.SetFocus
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
    LimpiarIt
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
        If Combo1.Text <> "" Then
            BCombo Me, Combo1, "Cptos_Pagos", "Descripcion", "IdConcepto", 2, "", Cptos
            If Combo1.Tag <> "" Then
                Text2.Text = Combo1.Text
                Text5.SetFocus
            End If
        Else
            Combo1.Tag = ""
            Text2.SetFocus
        End If
    End If
End Sub


Private Sub Combo2_GotFocus()
    Foco Combo2
End Sub


Private Sub Combo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Fil = "CLASE = 'V' or CLASE = 'D' or CLASE = 'E'"
        BCombo Me, Combo2, "Carteras", "Descripcion", "Codigo", 2, Format$(Fil), Cart
        If Combo2.Tag <> "" Then
            LlenarGrid4
            Text6.SetFocus
        End If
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
            '----------------------------------------------------
            If Cart("Clase") = "V" Or Cart("Clase") = "D" Then
                EsV = True
                Combo2.Text = Combo6.Text
                Combo2.Tag = Combo6.Tag
                Frame2(1).Visible = True
                Combo2_KeyPress 13
            Else
                EsV = False
                Text9.Text = ADecimal(gbSepDec, CDbl(FloatText2.Text) - CDbl(FloatText1.Text))
                Text10.SetFocus
            End If
            '------------------------------------------------------
        End If
    End If
End Sub


Private Sub Command1_Click()
    Nro = InputBox("Ingrese Nº de Orden de Pago", "Búsqueda de Ordenes")
    If Not IsNumeric(Nro) Then Exit Sub
    If Val(Nro) > 0 Then TraigoxNro (Nro)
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
        ValidarDatos
        If EncontroVal = 0 Then Grabar
        
    Else    'Borrar Pago
        If InStr(Permiso, "B") = 0 Then
            MsgBox "No tiene autorización para Borrar", vbCritical
            Exit Sub
        End If

        Mov.Index = "Tipo+Nro"
        Mov.Seek "=", "OPD", IntText1
        If Not Mov.NoMatch Then
            res = MsgBox("¿ Confirma eliminar el pago ?", 36)
            If res = 6 Then
                Borrar
                MsgBox "El pago ha sido borrado", 64, "ELIMINACION OK"
                Command3D2_Click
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
                If AgrBut.Enabled = True Then AgrBut.SetFocus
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




Private Sub DBGrid2_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    LeoDatosM ByVal RowBuf, StartLocation, ByVal ReadPriorRows, Matriz2, ByVal mFils2
End Sub


Private Sub DBGrid1_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    LeoDatosM ByVal RowBuf, StartLocation, ByVal ReadPriorRows, Matriz1, ByVal mFils1
End Sub






Private Sub DBGrid4_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    LeoDatosM ByVal RowBuf, StartLocation, ByVal ReadPriorRows, Matriz4, ByVal mFils4
End Sub


Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Consultar", vbCritical
        Exit Sub
    End If
    
    IntText1.SetFocus
End Sub

Private Sub LlenarGrid4()
    mFils4 = -1
    mCols4 = 9
    Erase Matriz4
    Set Snp = Nothing
    xCons = "Valores a depositar"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Car = Combo2.Tag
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
           ' Matriz4(6, F) = Snp("Cta-Contable")
            Matriz4(7, F) = ADecimal(gbSepDec, Snp("Debitos"))
            Matriz4(8, F) = Snp("Nro-Int")
            If F <> mFils4 - 1 Then Snp.MoveNext
        Next F
    End If
    DBGrid4.Refresh
End Sub


Private Sub LimpiarIt2()
    EsV = False
    Text6 = ""
    Text7 = ""
    Text7.Enabled = False
    Combo2.Text = ""
    Combo2.Tag = ""
    Frame2(1).Visible = False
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
    Set Cptos = DB.OpenRecordset("Cptos_Pagos")

    Fil = "CLASE <> 'XC' and CLASE <> 'XP' and CLASE <> 'RGC' and CLASE <> 'RGP'"
    LlenoF "Carteras", Combo6, "Descripcion", Format$(Fil)
    
    Lleno Cptos, Combo1, "Descripcion"
    
    Limpiar
    
    Permiso = qPermisos(ByVal gbNivel, "PRV06")
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Erase Matriz2
End Sub



Private Sub LlenarGrid1()
    mFils1 = -1
    mCols1 = 4
    Erase Matriz1
    Set Snp = Nothing
    xCons = "OPDirecta_Cptos"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Nro = IntText1
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils1 = Snp.RecordCount
        ReDim Matriz1(mCols1, mFils1)
        For F = 0 To mFils1 - 1
            Matriz1(0, F) = F + 1
            Matriz1(1, F) = Snp("Comprobante")
            Matriz1(2, F) = ADecimal(gbSepDec, Snp("Creditos"))
            Matriz1(3, F) = Snp("IdCpto_Pago")
            If F <> mFils1 - 1 Then Snp.MoveNext
        Next F
    End If
    DBGrid1.Refresh
End Sub

Private Sub LlenarGrid2()
    mFils2 = -1
    mCols2 = 8
    Erase Matriz2
    xCons = "OPDirecta_Valores"
    Set QryVal = DB.QueryDefs(xCons)
    QryVal!Nro = IntText1.Text
    Set SnpVal = QryVal.OpenRecordset(dbOpenSnapshot)

    If SnpVal.RecordCount > 0 Then
        SnpVal.MoveLast: SnpVal.MoveFirst
        mFils2 = SnpVal.RecordCount
        ReDim Matriz2(mCols2, mFils2)
        For F = 0 To mFils2 - 1
            Matriz2(0, F) = F + 1
            Matriz2(1, F) = SnpVal("Descripcion")
            Matriz2(2, F) = SnpVal("Cartera")
            Matriz2(3, F) = SnpVal("Comprobante")
            Matriz2(4, F) = SnpVal("Det-Banco")
            Matriz2(5, F) = SnpVal("Fecha-Vto")
            Matriz2(6, F) = ADecimal(gbSepDec, SnpVal("Creditos"))
            Matriz2(7, F) = SnpVal("Nro-Int")
            If F <> mFils2 - 1 Then SnpVal.MoveNext
        Next F
    End If
    DBGrid2.Refresh
End Sub

Private Sub Grabar()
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
    GrabarMov
    '-----------------------------------------------------------
    MsgBox "PAGO Nº : " & Trim(IntText1), 64, "GRABACION OK"
    
    ImpYaOPD.IntText2.Text = Text3.Text
    ImpYaOPD.IntText2.Tag = IntText1.Text
    ImpYaOPD.IntText2.Locked = True
    ImpYaOPD.Show 1
    
    Command3D2_Click
End Sub




Private Sub GrabarMov()
    '-------------- Cabecera
    Mov.AddNew
    Mov("Tipo") = "OPD"
    Mov("Numero") = IntText1
    Mov("Fecha") = DateText1
    Mov("Proveedor") = 0
    Mov("Detalle") = Trim(Text1.Text)
    Mov("Nro-OP") = Trim(Text3.Text)
    Mov("Neto") = FloatText2.Text
    Mov.Update
    '-------------- Items
    For i = 0 To mFils1 - 1
        If CDbl(Matriz1(2, i)) <> 0 Then
            ItMov.AddNew
            ItMov("Tipo") = "OPD"
            ItMov("Numero") = IntText1
            '---------------------------
            Cl = "XP"
            'Ba = ""
            'Ct = ""
            ItMov("Clase") = Cl
            'ItMov("Banco") = Ba
            'ItMov("Cta-Contable") = Ct
            '---------------------------
            ItMov("Nro-Int") = 0
            If Matriz1(1, i) <> "" Then ItMov("Comprobante") = Matriz1(1, i)
            If Matriz1(3, i) <> "" Then ItMov("IdCpto_Pago") = Matriz1(3, 1)
            ItMov("Fecha") = DateText1
            ItMov("Importe") = Matriz1(2, i)
            ItMov("Debitos") = 0
            ItMov("Creditos") = Matriz1(2, i)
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
        ItMov("Tipo") = "OPD"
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
        If Cl = "V" Or Cl = "D" Then ItMov("Nro-Int") = Matriz2(7, i)
        '-----------------------------------------------------------
        ItMov("Comprobante") = Matriz2(3, i)
        ItMov("Det-Banco") = Matriz2(4, i)
        ItMov("Fecha") = DateText1
        ItMov("Fecha-Vto") = Matriz2(5, i)
        ItMov("Creditos") = Matriz2(6, i)
        ItMov("Importe") = Matriz2(6, i)
        If Cl = "C" Or Cl = "O" Then ItMov("Saldo") = Matriz2(6, i)
        ItMov.Update
        'Esto es por si paga con un cheque recibido
        '------------------------------------------------------
        'Si es V o D le actualizo el saldo
        If Cl = "V" Or Cl = "D" Then
            ItMov.Index = "Tipo+NInt"
            ItMov.Seek "=", "COBR", Trim(Matriz2(7, i))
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
    IntText1.SelStart = 0
    IntText1.SelLength = Len(IntText1.Text)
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
            Mov.Seek "=", "OPD", IntText1
            If Mov.NoMatch Then     'Alta
                Alta = True
                
                Set xOP = DB.OpenRecordset("SELECT Max([MOVIMIENTOS].[NRO-OP])+1 AS ProxOP FROM MOVIMIENTOS")
                If xOP.RecordCount > 0 Then
                    xOP.MoveFirst
                    Text3.Text = Format(xOP("ProxOP"), "00000000")
                End If
                Set xOP = Nothing

                
                Command3D1.Caption = "&Registrar Pago"
                Command3D5.Enabled = True
                
                mFils2 = -1
                Erase Matriz2
                DBGrid2.Refresh
                mFils1 = -1
                Erase Matriz1
                DBGrid1.Refresh
                AgrBut.Enabled = True
                BorBut.Enabled = True
                
                DateText1 = Date
                DateText1.SetFocus
            Else        'Consulta / Modificación
                Alta = False
                Command3D1.Caption = "&Borrar Pago"
                TraerDatos
                Command3D2.SetFocus
            End If
            IntText1.Locked = True
        End If
    End If
End Sub


Private Sub Limpiar()
    mFils2 = -1
    mCols2 = 8
    Erase Matriz2
    DBGrid2.Refresh
    Text1.Text = ""
    Text3.Text = ""
    BorroFechaL DateText1
    IntText1.Text = 0: IntText1.Locked = False
    FloatText1.Text = ADecimal(gbSepDec, 0)
    FloatText2.Text = ADecimal(gbSepDec, 0)
    Frame3D2.Visible = False
    Command3D1.Enabled = False
    Command1.Enabled = True
    Alta = False
    '-----------
    Text7 = ADecimal(gbSepDec, 0)
    mFils1 = -1
    mCols1 = 4
    Erase Matriz1
    DBGrid1.Refresh
    LimpiarIt
    LimpiarVal
    AgrBut.Enabled = False
    AgrBut2.Enabled = False
    BorBut.Enabled = False
    BorBut2.Enabled = False
    Frame1.Visible = False
    '-----------------------
    LimpiarIt2
    mFils4 = -1
    mCols4 = 10
    Erase Matriz4
    DBGrid4.Refresh
End Sub

Private Sub MeFijo()
    If CDbl(FloatText1) = CDbl(FloatText2) Then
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
        X = Val(Text12)       'X = #
        fff = -1
        For k = 0 To mFils2 - 1
            If Val(Matriz2(0, k)) = X Then
                fff = k
                Impor = CDbl(Matriz2(6, k))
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
        LimpiarVal
        Frame1.Visible = False
        MeFijo
    End If
End Sub




Private Sub Text2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text2.Text <> "" Then
            Text5.SetFocus
        Else
            If Combo1.Tag <> "" Then
                Combo1.SetFocus
            Else
                Text5.SetFocus
            End If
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

Private Sub TraerDatos()
    If IsDate(Mov("Fecha")) Then DateText1 = Mov("Fecha")
    If Mov("Nro-OP") <> "" Then Text3 = Mov("Nro-OP")
    If Mov("Detalle") <> "" Then Text1 = Mov("Detalle")
    If Mov("Neto") <> "" Then
        FloatText2.Text = ADecimal(gbSepDec, Mov("Neto"))
        FloatText1.Text = ADecimal(gbSepDec, Mov("Neto"))
    End If
    '---------------------------
    Command3D1.Enabled = True
    Command3D5.Enabled = False
    LlenarGrid1
    LlenarGrid2
    Frame3D2.Visible = True
End Sub



Private Sub ValidarDatos()
    If Not IsDate(DateText1) Then
        EncontroVal = 1
        DateText1.SetFocus
        Exit Sub
    End If
    'Si no ingresó nada
    If mFils1 <= 0 Then
        EncontroVal = 1
        Exit Sub
    End If
End Sub

Private Sub Text4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text4) Then
            If Val(Text4.Text) = 0 Then
                Text4.Text = ""
                Exit Sub
            End If
            X = Val(Text4.Text)
            fff = -1
            For k = 0 To mFils1 - 1
                If Val(Matriz1(0, k)) = X Then
                    fff = k
                    Text2.Text = Matriz1(1, k)
                    Text5.Text = Matriz1(2, k)
                    If Matriz1(3, k) <> 0 Then
                        Combo1.Tag = Matriz1(3, k)
                        Combo1.Text = Matriz1(1, k)
                    Else
                        Combo1.Tag = ""
                        Combo1.Text = ""
                    End If
                    Exit For
                End If
            Next k
            If fff >= 0 Then
                r = MsgBox("¿Confirma la eliminación del ítem # " & Text4.Text & "?", 36)
                If r = 6 Then
                    FloatText2.Text = ADecimal(gbSepDec, CDbl(FloatText2.Text) - CDbl(Text5.Text))
                    BorroFilaM DBGrid1, ByVal fff, Matriz1, mFils1, mCols1
                    Renumero1
                End If
            End If
            LimpiarIt
            AgrBut.SetFocus
        Else
            Text4.Text = ""
        End If
    End If
End Sub


Private Sub Text5_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text5) Then
            X = Val(Text4) - 1    '# ítem
            'Agrego línea con los datos de la matriz original, pero con el importe cancelado
            If mFils1 < 0 Then mFils1 = 0
            mFils1 = mFils1 + 1
            ReDim Preserve Matriz1(mCols1, mFils1)
            '-------------------------------------
            Matriz1(0, mFils1 - 1) = mFils1
            Matriz1(1, mFils1 - 1) = Text2.Text
            Matriz1(2, mFils1 - 1) = ADecimal(gbSepDec, Text5.Text)
            If Combo1.Tag <> "" Then
                Matriz1(3, mFils1 - 1) = Combo1.Tag
            Else
                Matriz1(3, mFils1 - 1) = 0
            End If
            '-------------------------------------
            DBGrid1.Refresh
            FloatText2.Text = ADecimal(gbSepDec, CDbl(FloatText2.Text) + CDbl(Text5.Text))
            LimpiarIt
            AgrBut.SetFocus
        Else
            Text5.Text = ADecimal(gbSepDec, 0)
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
                   '     LimpiarIt2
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
        If IsNumeric(Text7.Text) Then
            Text7.Text = ADecimal(gbSepDec, Text7.Text)
            X = Val(Text6.Text) - 1     '# ítem
            '-------------------------------------
            Text10.Text = Matriz4(1, X)
            Text11.Text = Matriz4(3, X)
            DateText2.Text = Matriz4(2, X)
            Text8.Text = Matriz4(8, X)
            Text9.Text = Text7.Text
            LimpiarIt2
            Text9_KeyPress 13
            '-------------------------------------
        Else
            Text7.Text = ADecimal(gbSepDec, 0)
        End If
    End If
End Sub


Private Sub Text9_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text9) Then
            EncontroVal = 0
            ValidarVal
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
                Matriz2(6, mFils2 - 1) = Text9.Text
                Matriz2(7, mFils2 - 1) = Text8.Text
                
                DBGrid2.Refresh
                '---------------
                FloatText1.Text = ADecimal(gbSepDec, CDbl(FloatText1.Text) + CDbl(Text9.Text))
                LimpiarVal
                MeFijo
            End If
        Else
            Text9 = ADecimal(gbSepDec, 0)
        End If
    End If
End Sub


