VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form Depositos 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Depósitos"
   ClientHeight    =   7335
   ClientLeft      =   30
   ClientTop       =   330
   ClientWidth     =   10890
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
   Icon            =   "deposito.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7335
   ScaleWidth      =   10890
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Caption         =   "Grabar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   7200
      Picture         =   "deposito.frx":058A
      Style           =   1  'Graphical
      TabIndex        =   48
      ToolTipText     =   "Guardar los cambios"
      Top             =   120
      Width           =   1005
   End
   Begin VB.CommandButton Command3D2 
      Appearance      =   0  'Flat
      Caption         =   "Cancelar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   8280
      Picture         =   "deposito.frx":060B
      Style           =   1  'Graphical
      TabIndex        =   47
      ToolTipText     =   "Cancelar las modificaciones"
      Top             =   120
      Width           =   1050
   End
   Begin VB.Frame Frame2 
      Caption         =   "   Seleccionar comprobante ...   "
      ForeColor       =   &H00008000&
      Height          =   3855
      Index           =   1
      Left            =   240
      TabIndex        =   14
      Top             =   2640
      Width           =   10455
      Begin VB.CommandButton Command3D5 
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
         Left            =   8880
         Picture         =   "deposito.frx":0915
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   480
         Width           =   1095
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
         Left            =   6360
         TabIndex        =   9
         Text            =   "0"
         Top             =   600
         Width           =   495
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
         Left            =   7320
         Locked          =   -1  'True
         TabIndex        =   10
         Text            =   "0.00"
         Top             =   600
         Width           =   1185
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
         Left            =   1200
         Locked          =   -1  'True
         Sorted          =   -1  'True
         TabIndex        =   8
         Text            =   "Combo12"
         Top             =   600
         Width           =   3975
      End
      Begin MSDBGrid.DBGrid DBGrid1 
         Height          =   1935
         Left            =   480
         OleObjectBlob   =   "deposito.frx":0E9F
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   1440
         Width           =   9525
      End
      Begin VB.Label Label29 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "COMPROBANTES PENDIENTES"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   480
         TabIndex        =   19
         Top             =   1200
         Width           =   9525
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
         Left            =   6120
         TabIndex        =   17
         Top             =   600
         Width           =   105
      End
      Begin VB.Label Label6 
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
         TabIndex        =   16
         Top             =   600
         Width           =   90
      End
      Begin VB.Label Label4 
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
         Left            =   600
         TabIndex        =   15
         Top             =   600
         Width           =   510
      End
   End
   Begin VB.Frame Frame2 
      Height          =   1815
      Index           =   0
      Left            =   720
      TabIndex        =   20
      Top             =   1800
      Width           =   8535
      Begin VB.CommandButton Command1 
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
         Left            =   6960
         Picture         =   "deposito.frx":23C9
         Style           =   1  'Graphical
         TabIndex        =   46
         Top             =   960
         Width           =   1095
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
         Left            =   6720
         TabIndex        =   45
         Text            =   "0"
         Top             =   1080
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.TextBox Text9 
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
         TabIndex        =   7
         Text            =   "0.00"
         Top             =   1080
         Width           =   1335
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
         Left            =   480
         Sorted          =   -1  'True
         TabIndex        =   5
         Text            =   "Combo4"
         Top             =   1080
         Width           =   3015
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
         Left            =   5160
         MaxLength       =   18
         TabIndex        =   4
         Text            =   "Text11"
         Top             =   480
         Width           =   2895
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
         Left            =   480
         Sorted          =   -1  'True
         TabIndex        =   2
         Text            =   "Combo6"
         Top             =   480
         Width           =   3015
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
         Left            =   3720
         TabIndex        =   3
         Text            =   "0"
         Top             =   480
         Width           =   1212
      End
      Begin MSMask.MaskEdBox DateText2 
         Height          =   300
         Left            =   3720
         TabIndex        =   6
         Top             =   1080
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
         Format          =   "DD/MM/YYYY"
         Mask            =   "99/99/9999"
         PromptChar      =   "_"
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
         Left            =   5160
         TabIndex        =   26
         Top             =   840
         Width           =   525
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
         Left            =   480
         TabIndex        =   25
         Top             =   840
         Width           =   960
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
         Left            =   5160
         TabIndex        =   24
         Top             =   240
         Width           =   1020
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
         Left            =   3720
         TabIndex        =   23
         Top             =   840
         Width           =   645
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
         Left            =   480
         TabIndex        =   22
         Top             =   240
         Width           =   510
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
         Left            =   3720
         TabIndex        =   21
         Top             =   240
         Width           =   945
      End
   End
   Begin VB.Frame Frame3 
      Height          =   855
      Left            =   9600
      TabIndex        =   42
      Top             =   5640
      Visible         =   0   'False
      Width           =   1095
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
         Left            =   480
         TabIndex        =   43
         Text            =   "0"
         Top             =   360
         Width           =   375
      End
      Begin VB.Label Label5 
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
         TabIndex        =   44
         Top             =   360
         Width           =   105
      End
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
      Picture         =   "deposito.frx":2953
      Style           =   1  'Graphical
      TabIndex        =   41
      Top             =   5040
      Width           =   1095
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
      Picture         =   "deposito.frx":2EDD
      Style           =   1  'Graphical
      TabIndex        =   40
      Top             =   4440
      Width           =   1095
   End
   Begin VB.TextBox FloatText1 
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
      Left            =   7920
      Locked          =   -1  'True
      TabIndex        =   38
      TabStop         =   0   'False
      Text            =   "0.00"
      Top             =   3480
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
      Left            =   9600
      Picture         =   "deposito.frx":3467
      Style           =   1  'Graphical
      TabIndex        =   37
      Top             =   1200
      Width           =   1095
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
      Left            =   9600
      Picture         =   "deposito.frx":39F1
      Style           =   1  'Graphical
      TabIndex        =   36
      Top             =   1800
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Height          =   855
      Left            =   9600
      TabIndex        =   33
      Top             =   2400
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
         TabIndex        =   34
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
         TabIndex        =   35
         Top             =   360
         Width           =   105
      End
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
      Left            =   8040
      Locked          =   -1  'True
      TabIndex        =   29
      TabStop         =   0   'False
      Text            =   "0.00"
      Top             =   6720
      Width           =   1290
   End
   Begin VB.TextBox IntText1 
      Alignment       =   2  'Center
      ForeColor       =   &H000000FF&
      Height          =   285
      Left            =   1920
      TabIndex        =   0
      Text            =   "0"
      Top             =   150
      Width           =   1095
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   3945
      TabIndex        =   1
      Top             =   150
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
   Begin MSDBGrid.DBGrid DBGrid3 
      Height          =   2175
      Left            =   240
      OleObjectBlob   =   "deposito.frx":3F7B
      TabIndex        =   28
      Top             =   4440
      Width           =   9135
   End
   Begin MSDBGrid.DBGrid DBGrid2 
      Height          =   2175
      Left            =   240
      OleObjectBlob   =   "deposito.frx":5649
      TabIndex        =   31
      Top             =   1200
      Width           =   9135
   End
   Begin VB.Label Label8 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Total Débitos"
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
      Left            =   6840
      TabIndex        =   39
      Top             =   3480
      Width           =   945
   End
   Begin VB.Label Label12 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "ENTRADAS / DEBITOS"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   240
      TabIndex        =   32
      Top             =   960
      Width           =   9135
   End
   Begin VB.Label Label26 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Total Créditos"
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
      Left            =   6840
      TabIndex        =   30
      Top             =   6720
      Width           =   975
   End
   Begin VB.Label Label30 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "SALIDAS / CREDITOS"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   240
      TabIndex        =   27
      Top             =   4200
      Width           =   9135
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
      Left            =   3345
      TabIndex        =   13
      Top             =   180
      Width           =   450
   End
   Begin VB.Label Label31 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Depósito Nº"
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
      Left            =   960
      TabIndex        =   12
      Top             =   180
      Width           =   855
   End
End
Attribute VB_Name = "Depositos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim EsV As Boolean

Dim Ctas As Recordset
Dim Clte As Recordset
Dim qCC As QueryDef
Dim CtaCte As Recordset
Dim ContD As Recordset
Dim ContF As Recordset
Dim ContVD As Recordset
Dim Cobrador As Recordset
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
Dim Alta As Integer

Dim op As String  'Movimiento = D:Débito / C:Crédito
Dim Permiso As String
Private Sub Borro()
    'Me fijo si hay un V o D para actualizar el saldo
    Cart.Index = "Codigo"
    For i = 0 To mFils3 - 1
        Cart.Seek "=", Matriz3(2, i)
        If Not Cart.NoMatch Then
            Cl = Cart("Clase")
            If Cl = "V" Or Cl = "D" Then
                ItMov.Index = "Tipo+NInt"
                ItMov.Seek "=", "COBR", Matriz3(9, i)
                If Not ItMov.NoMatch Then
                    ItMov.Edit
                    ItMov("Saldo") = Matriz3(8, i)
                    ItMov.Update
                End If
            End If
        End If
    Next i
    DB.Execute "Delete * from MOVIMIENTOS where TIPO = 'DEPO' and NUMERO = " & IntText1
    DB.Execute "Delete * from [MOVIMIENTOS ITEMS] where TIPO = 'DEPO' and NUMERO = " & IntText1
End Sub

Private Sub LimpioIt()
    EsV = False
    Text4 = ""
    Text5 = ""
    Text5.Enabled = False
    Combo12.Text = ""
    Combo12.Tag = ""
    Frame2(1).Visible = False
End Sub

Private Sub LimpioVal()
    op = ""
    Combo6.Text = "": Combo6.Tag = ""
    Text10 = ""
    Text11 = ""
    BorroFechaL DateText2
    Combo4.Text = "": Combo4.Tag = ""
    Text9 = ""
    Text2 = 0
    Combo6.Enabled = False
    Text10.Enabled = False
    Text11.Enabled = False
    DateText2.Enabled = False
    Combo4.Enabled = False
    Text9.Enabled = False
    AgrBut2.Enabled = True
    BorBut2.Enabled = True
    AgrBut.Enabled = True
    BorBut.Enabled = True
    Frame2(0).Visible = False
    Frame2(1).Visible = False
End Sub


Private Sub Renumero3()
    For i = 0 To mFils3 - 1
        Matriz3(0, i) = i + 1
    Next i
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
    Valido Me, Ctas, "Descripcion", Combo4.Text, "Codigo", Combo4
    If EncontroVal = 1 Then
        Combo4.Text = ""
        Combo4.Tag = ""
        Combo4.SetFocus
        Exit Sub
    End If
End Sub

Private Sub AgrBut_Click()
    op = "C"
    Combo6.Enabled = True
    Text10.Enabled = True
    Text11.Enabled = True
    DateText2.Enabled = True
    Combo4.Enabled = True
    Text9.Enabled = True
    DateText2 = DateText1
    Frame2(0).Visible = True
    '------------------------
    Fil = "CLASE = 'V' or CLASE = 'D' or CLASE = 'E'"
    LlenoF "Carteras", Combo6, "Descripcion", Format$(Fil)
    Combo6.SetFocus
End Sub

Private Sub AgrBut2_Click()
    op = "D"
    Combo6.Enabled = True
    Text10.Enabled = True
    Text11.Enabled = True
    DateText2.Enabled = True
    Combo4.Enabled = True
    Text9.Enabled = True
    DateText2 = DateText1
    Frame2(0).Visible = True
    '------------------------
    Fil = "CLASE = 'B'"
    LlenoF "Carteras", Combo6, "Descripcion", Format$(Fil)
    Combo6.SetFocus
End Sub

Private Sub BorBut_Click()
    Text1 = ""
    Frame3.Visible = True
    Text1.SetFocus
End Sub


Private Sub BorBut2_Click()
    Text12 = ""
    Frame1.Visible = True
    Text12.SetFocus
End Sub




Private Sub Combo12_GotFocus()
    Foco Combo12
End Sub

Private Sub Combo12_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
'        Fil = "CLASE <> 'XC' and CLASE <> 'XP' and CLASE <> 'RGC' and CLASE <> 'RGP'"
        Fil = "CLASE = 'V' or CLASE = 'D' or CLASE = 'E'"
        BCombo Me, Combo12, "Carteras", "Descripcion", "Codigo", 2, Format$(Fil), Cart
        If Combo12.Tag <> "" Then
            LlenoGrid1
            Text4.SetFocus
        End If
    End If
End Sub







Private Sub Combo4_GotFocus()
    Foco Combo4
End Sub


Private Sub Combo4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo4, "Cuentas Contables", "Descripcion", "Codigo", 2, "", Ctas
        If Combo4.Tag <> "" Then DateText2.SetFocus
    End If
End Sub


Private Sub Combo6_GotFocus()
    Foco Combo6
End Sub


Private Sub Combo6_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If op = "C" Then
            Fil = "CLASE = 'V' or CLASE = 'D' or CLASE = 'E'"
        Else
            Fil = "CLASE = 'B'"
        End If
        BCombo Me, Combo6, "Carteras", "Descripcion", "Codigo", 2, Format$(Fil), Cart
        If Combo6.Tag <> "" Then
            Combo4.Text = Cart("Cta-Contable")
            Combo4.Tag = Cart("Cta-Contable")
            If op = "C" And (Cart("Clase") = "V" Or Cart("Clase") = "D") Then
                EsV = True
                Combo12.Text = Combo6.Text
                Combo12.Tag = Combo6.Tag
                Frame2(1).Visible = True
                Combo12_KeyPress (13)
            Else
                EsV = False
                Text10.SetFocus
            End If
        End If
    End If
End Sub


Private Sub Command1_Click()
    LimpioVal
    Frame2(0).Visible = False
    MeFijo
End Sub

Private Sub Command3D1_Click()
'    On Error GoTo ErrorHandler
    'DBengine.BeginTrans
    If Alta = True Then     'Grabar
        If InStr(Permiso, "A") = 0 Then
            MsgBox "No tiene autorización para dar de Alta", vbCritical
            Exit Sub
        End If
        
        EncontroVal = 0
        ValidoDatos
        If EncontroVal = 0 Then
            Grabo
            Command3D2_Click
        End If
    Else    'Borrar
        If InStr(Permiso, "B") = 0 Then
            MsgBox "No tiene autorización para dar de Baja", vbCritical
            Exit Sub
        End If

        res = MsgBox("¿ Confirma eliminar el Depósito ?", 36)
        If res = 6 Then
            Borro
            MsgBox "El depósito ha sido borrado", 64, "ELIMINACION OK"
            Command3D2_Click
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
    LimpioIt
    MeFijo
End Sub

Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If Alta Then
        If KeyAscii = 13 Then
            If Not IsDate(DateText1) Then
                BorroFechaL DateText1
            Else
                If AgrBut2.Enabled = True Then AgrBut2.SetFocus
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
    Set ContD = DB.OpenRecordset("Contador Depositos")
    Set ContF = DB.OpenRecordset("Contador Facturas")
    Set ContVD = DB.OpenRecordset("Contador VD")
    Set Ctas = DB.OpenRecordset("Cuentas Contables")
    Set Cart = DB.OpenRecordset("Carteras")
    Set CtaCte = DB.OpenRecordset("Cta Cte")
    Set Mov = DB.OpenRecordset("Movimientos")
    Set ItMov = DB.OpenRecordset("Movimientos Items")

   ' Fil = "CLASE <> 'XC' and CLASE <> 'XP' and CLASE <> 'RGC' and CLASE <> 'RGP'"
    Fil = "CLASE = 'B'"
    LlenoF "Carteras", Combo6, "Descripcion", Format$(Fil)
    Fil = "CLASE = 'V' or CLASE = 'D' or CLASE = 'E'"
    LlenoF "Carteras", Combo12, "Descripcion", Format$(Fil)

    Lleno Ctas, Combo4, "Codigo"
    Limpio
    
    Permiso = qPermisos(ByVal gbNivel, "FAC11")
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Erase Matriz1
    Erase Matriz2
End Sub

Private Sub LlenoGrid1()
    mFils1 = -1
    mCols1 = 9
    Erase Matriz1
    Set Snp = Nothing
    xCons = "Valores a depositar"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Car = Combo12.Tag
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils1 = Snp.RecordCount
        ReDim Matriz1(mCols1, mFils1)
        For F = 0 To mFils1 - 1
            Matriz1(0, F) = F + 1
            Matriz1(1, F) = Format(Snp("Comprobante"), "00000000")
            Matriz1(2, F) = Snp("Fecha-Vto")
            Matriz1(3, F) = Snp("Det-Banco")
            Matriz1(4, F) = Snp("Descripcion")
            Matriz1(5, F) = Snp("Banco")
            Matriz1(6, F) = Snp("Cta-Contable")
            Matriz1(7, F) = Format(Snp("Debitos"), "Fixed")
            Matriz1(8, F) = Snp("Nro-Int")
            If F <> mFils1 - 1 Then Snp.MoveNext
        Next F
    End If
    DBGrid1.Refresh
End Sub

Private Sub LlenoGrid3()
    mFils3 = -1
    mCols3 = 10
    Erase Matriz3
    Set Snp = Nothing
    xCons = "Creditos Deposito"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Nro = IntText1.Text
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils3 = Snp.RecordCount
        ReDim Matriz3(mCols3, mFils3)
        For F = 0 To mFils3 - 1
            Matriz3(0, F) = F + 1
            Matriz3(1, F) = Snp("Carteras.Descripcion")
            Matriz3(2, F) = Snp("Cartera")
            Matriz3(3, F) = Snp("Comprobante")
            Matriz3(4, F) = Snp("Det-Banco")
            Matriz3(5, F) = Snp("Fecha-Vto")
            Matriz3(6, F) = Snp("Cuentas Contables.Descripcion")
            Matriz3(7, F) = Snp("Cta-Contable")
            Matriz3(8, F) = Format(Snp("Creditos"), "Fixed")
            Matriz3(9, F) = Snp("Nro-Int")
            If F <> mFils3 - 1 Then Snp.MoveNext
        Next F
    End If
    DBGrid3.Refresh
End Sub

Private Sub LlenoGrid2()
    mFils2 = -1
    mCols2 = 10
    Erase Matriz2
    xCons = "Debitos Deposito"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Nro = IntText1.Text
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils2 = Snp.RecordCount
        ReDim Matriz2(mCols2, mFils2)
        For F = 0 To mFils2 - 1
            Matriz2(0, F) = F + 1
            Matriz2(1, F) = Snp("Carteras.Descripcion")
            Matriz2(2, F) = Snp("Cartera")
            Matriz2(3, F) = Snp("Comprobante")
            Matriz2(4, F) = Snp("Det-Banco")
            Matriz2(5, F) = Snp("Fecha-Vto")
            Matriz2(6, F) = Snp("Cuentas Contables.Descripcion")
            Matriz2(7, F) = Snp("Cta-Contable")
            Matriz2(8, F) = Format(Snp("Debitos"), "Fixed")
            Matriz2(9, F) = Snp("Nro-Int")
            If F <> mFils2 - 1 Then Snp.MoveNext
        Next F
    End If
    DBGrid2.Refresh
End Sub

Private Sub Grabo()
    'Alta
    ContD.MoveFirst
    ContD.Edit
    Cont = ContD("Ultimo")
    ContD("Ultimo") = Cont + 1
    ContD.Update
    Cont = ContD("Ultimo")
    IntText1 = Cont
    '-------------- Cabecera
    Mov.AddNew
    Mov("Tipo") = "DEPO"
    Mov("Numero") = IntText1
    Mov("Fecha") = DateText1
    Mov("Neto") = FloatText2.Text
    Mov.Update
    '-------------- Movimientos
    GraboMov
    '-----------------------------------------------------------
    MsgBox "DEPOSITO Nº : " & Trim(IntText1), 64, "GRABACION OK"
    Command3D2_Click
End Sub

Private Sub GraboMov()
    '-------------- Entradas
    For i = 0 To mFils2 - 1
        If CDbl(Matriz2(8, i)) <> 0 Then
            ItMov.AddNew
            ItMov("Tipo") = "DEPO"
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
            ItMov("Cta-Contable") = Matriz2(7, i)
            ItMov("Nro-Int") = Matriz2(9, i)
            ItMov("Comprobante") = Matriz2(3, i)
            ItMov("Det-Banco") = Matriz2(4, i)
            ItMov("Fecha") = DateText1
            If IsDate(Matriz2(5, i)) Then ItMov("Fecha-Vto") = Matriz2(5, i)
            ItMov("Debitos") = Matriz2(8, i)
            ItMov("Creditos") = 0
            ItMov("Importe") = Matriz2(8, i)
            If Cl = "V" Or Cl = "D" Then ItMov("Saldo") = Matriz2(8, i)
            ItMov.Update
        End If
    Next i
    '-------------- Salidas
    For i = 0 To mFils3 - 1
        If CDbl(Matriz3(8, i)) <> 0 Then
            ItMov.AddNew
            ItMov("Tipo") = "DEPO"
            ItMov("Numero") = IntText1
            ItMov("Cartera") = Matriz3(2, i)
            Cl = ""
            Ba = ""
            Cart.Index = "Codigo"
            Cart.Seek "=", Matriz3(2, i)
            If Not Cart.NoMatch Then
                Cl = Cart("Clase")
                Ba = Cart("Banco")
            End If
            ItMov("Clase") = Cl
            ItMov("Banco") = Ba
            ItMov("Cta-Contable") = Matriz3(7, i)
            ItMov("Nro-Int") = Matriz3(9, i)
            If Matriz3(3, i) <> "" Then ItMov("Comprobante") = Matriz3(3, i)
            If Matriz3(4, i) <> "" Then ItMov("Det-Banco") = Matriz3(4, i)
            ItMov("Fecha") = DateText1
            If IsDate(Matriz3(5, i)) Then ItMov("Fecha-Vto") = Matriz3(5, i)
            ItMov("Debitos") = 0
            ItMov("Creditos") = Matriz3(8, i)
            ItMov("Importe") = CDbl(Matriz3(8, i)) * (-1)
            If Cl = "V" Or Cl = "D" Then ItMov("Saldo") = Matriz3(8, i) * (-1)
            ItMov.Update
            'Si es V o D le actualizo el saldo
            If Cl = "V" Or Cl = "D" Then
                ItMov.Index = "Tipo+NInt"
                ItMov.Seek "=", "COBR", Trim(Matriz3(9, i))
                If Not ItMov.NoMatch Then
                    ItMov.Edit
                    ItMov("Saldo") = 0
                    ItMov.Update
                End If
            End If
        End If
    Next i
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
            Mov.Seek "=", "DEPO", IntText1
            If Mov.NoMatch Then     'Alta
                Alta = True
                AgrBut.Enabled = True
                AgrBut2.Enabled = True
                mFils2 = -1
                Erase Matriz2
                DBGrid2.Refresh
                mFils3 = -1
                Erase Matriz3
                DBGrid3.Refresh
               
                Command3D1.Caption = "&Grabar"
                Command3D5.Enabled = True
                DateText1 = Date
                DateText1.SetFocus
            Else        'Consulta / Modificación
                Alta = False
                Command3D1.Caption = "&Borrar"
                TraigoDatos
                Command3D2.SetFocus
            End If
            IntText1.Locked = True
        End If
    End If
End Sub


Private Sub Limpio()
    mFils1 = -1
    mCols1 = 9
    Erase Matriz1
    DBGrid1.Refresh
    mFils2 = -1
    mCols2 = 10
    Erase Matriz2
    DBGrid2.Refresh
    mFils3 = -1
    mCols3 = 10
    Erase Matriz3
    DBGrid3.Refresh
    '----------------
    Combo12.Text = "": Combo12.Tag = ""
    BorroFechaL DateText1
    IntText1.Text = 0: IntText1.Locked = False
    FloatText1.Text = "0.00"
    FloatText2.Text = "0.00"
    Command3D1.Enabled = False
    Alta = False
    '-----------
    Text7 = "0.00"
    LimpioIt
    LimpioVal
    AgrBut.Enabled = False
    AgrBut2.Enabled = False
    BorBut.Enabled = False
    BorBut2.Enabled = False
    Frame1.Visible = False
    '------------
    Frame2(0).Visible = False
    Frame2(1).Visible = False
End Sub

Private Sub MeFijo()
    If CDbl(FloatText1) = CDbl(FloatText2) Then
        If CDbl(FloatText1) = 0 Then
            Command3D1.Enabled = False
            AgrBut2.SetFocus
        Else
            Command3D1.Enabled = True
            Command3D1.SetFocus
        End If
    Else
        Command3D1.Enabled = False
        If CDbl(FloatText1) < CDbl(FloatText2) Then
            AgrBut2.SetFocus
        Else
            AgrBut.SetFocus
        End If
    End If
End Sub


Private Sub Label2_Click()

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        X = Val(Text1)       'X = #
        fff = -1
        For k = 0 To mFils3 - 1
            If Val(Matriz3(0, k)) = X Then
                fff = k
                Impor = CDbl(Matriz3(8, k))
                Exit For
            End If
        Next k
        If fff >= 0 Then
            FloatText2 = Format(CDbl(FloatText2) - Impor, "Fixed")
            BorroFilaM DBGrid3, ByVal fff, Matriz3, mFils3, mCols3
            Renumero3
        End If
        LimpioVal
        Frame3.Visible = False
        MeFijo
    End If
End Sub


Private Sub Text10_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text11.SetFocus
    End If
End Sub


Private Sub Text11_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Combo4.SetFocus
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
            FloatText1 = Format(CDbl(FloatText1) - Impor, "Fixed")
            BorroFilaM DBGrid2, ByVal fff, Matriz2, mFils2, mCols2
            Renumero2
        End If
        LimpioVal
        Frame1.Visible = False
        MeFijo
    End If
End Sub



Private Sub TraigoDatos()
    If IsDate(Mov("Fecha")) Then DateText1 = Mov("Fecha")
    If Mov("Neto") <> "" Then
        FloatText2 = Format(Mov("Neto"), "Fixed")
        FloatText1 = Format(Mov("Neto"), "Fixed")
    End If
    '---------------------------
    Command3D1.Enabled = True
    Command3D5.Enabled = False
    LlenoGrid2
    LlenoGrid3
End Sub

Private Sub TraigoPdtes()
    LlenoGrid1
    If mFils1 > 0 Then
        Command3D1.Enabled = False
       ' Frame3D1.Visible = True
    Else
        Command3D1.Enabled = False
       ' Frame3D1.Visible = True
    End If
End Sub

Private Sub ValidoDatos()
    If Not IsDate(DateText1) Then
        EncontroVal = 1
        DateText1.SetFocus
        Exit Sub
    End If
    'Si no balancea
    If CDbl(FloatText1) <> CDbl(FloatText2) Then
        EncontroVal = 1
        Exit Sub
    End If
    'Si no ingresó nada
    If mFils3 <= 0 Or mFils2 <= 0 Then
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
            'Busco renglón
            X = Val(Text4) - 1
            '----------------------
            If X > mFils1 - 1 Then
                Text4 = ""
            Else
                'Chequeo que no se repita en la otra grilla
                For k = 0 To mFils3 - 1
                    'If Val(Matriz3(9, k)) = Val(Matriz2(8, x)) Then    ???????? 25/02
                    If Val(Matriz3(9, k)) = Val(Matriz1(8, X)) Then
                        MsgBox "Item repetido", vbCritical
                        LimpioIt
                        MeFijo
                        Exit Sub
                    End If
                Next k
                Text5 = Matriz1(7, X)
                Text5_KeyPress (13)
            End If
        Else
            Text4 = ""
        End If
    End If
End Sub


Private Sub Text5_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text5) Then
            X = Val(Text4) - 1    '# ítem
            '-------------------------------------
            Text10 = Matriz1(1, X)
            Text11 = Matriz1(3, X)
            DateText2 = Matriz1(2, X)
            Combo4.Text = Matriz1(6, X)
            Combo4.Tag = Matriz1(6, X)
            Text2 = Matriz1(8, X)
            Text9 = Text5
            Text9_KeyPress (13)
            '-------------------------------------
        Else
            Text5 = ADecimal(gbSepDec, 0)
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
                If op = "D" Then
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
                    Matriz2(9, mFils2 - 1) = 0
                    DBGrid2.Refresh
                    FloatText1 = Format(CDbl(FloatText1) + CDbl(Text9), "Fixed")
                Else
                    If mFils3 < 0 Then mFils3 = 0
                    mFils3 = mFils3 + 1
                    ReDim Preserve Matriz3(mCols3, mFils3)
                    Matriz3(0, mFils3 - 1) = mFils3
                    Matriz3(1, mFils3 - 1) = Combo6.Text
                    Matriz3(2, mFils3 - 1) = Combo6.Tag
                    Matriz3(3, mFils3 - 1) = Text10
                    Matriz3(4, mFils3 - 1) = Text11
                    If IsDate(DateText2) Then Matriz3(5, mFils3 - 1) = DateText2
                    Matriz3(6, mFils3 - 1) = Combo4.Text
                    Matriz3(7, mFils3 - 1) = Combo4.Tag
                    Matriz3(8, mFils3 - 1) = Text9
                    Matriz3(9, mFils3 - 1) = Text2
                    DBGrid3.Refresh
                    FloatText2 = Format(CDbl(FloatText2) + CDbl(Text9), "Fixed")
                End If
                LimpioIt
                LimpioVal
                MeFijo
            End If
        Else
            Text9 = ""
        End If
    End If
End Sub


