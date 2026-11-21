VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form PagosVs 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Pagos Varios"
   ClientHeight    =   7200
   ClientLeft      =   30
   ClientTop       =   330
   ClientWidth     =   11730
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
   ScaleWidth      =   11730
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
      Left            =   10320
      Picture         =   "PagosVs.frx":57E2
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Cancelar las modificaciones"
      Top             =   50
      Width           =   690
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
      Left            =   11040
      Picture         =   "PagosVs.frx":5AEC
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Buscar"
      Top             =   50
      Width           =   615
   End
   Begin VB.Frame Frame3D2 
      Height          =   3135
      Left            =   0
      TabIndex        =   22
      Top             =   4080
      Width           =   11730
      Begin VB.Frame Frame1 
         Height          =   1095
         Left            =   10200
         TabIndex        =   38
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
            TabIndex        =   39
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
            TabIndex        =   40
            Top             =   480
            Width           =   105
         End
      End
      Begin VB.CommandButton Command3D1 
         Appearance      =   0  'Flat
         Caption         =   "&Registrar Pago"
         Height          =   1095
         Left            =   10200
         Picture         =   "PagosVs.frx":64EE
         Style           =   1  'Graphical
         TabIndex        =   50
         Top             =   480
         Width           =   1215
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
         Left            =   9240
         Picture         =   "PagosVs.frx":CD40
         Style           =   1  'Graphical
         TabIndex        =   49
         ToolTipText     =   "Borrar"
         Top             =   1080
         Width           =   735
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
         Left            =   9240
         Picture         =   "PagosVs.frx":D2CA
         Style           =   1  'Graphical
         TabIndex        =   48
         ToolTipText     =   "Agregar"
         Top             =   480
         Width           =   735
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
         TabIndex        =   14
         Text            =   "Text3"
         Top             =   2640
         Width           =   1335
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
         Left            =   9960
         TabIndex        =   16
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
         TabIndex        =   12
         Text            =   "Text11"
         Top             =   2040
         Width           =   4095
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
         Left            =   2880
         TabIndex        =   11
         Text            =   "0"
         Top             =   2040
         Width           =   1575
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
         TabIndex        =   10
         Text            =   "Combo6"
         Top             =   2040
         Width           =   2535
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
         Left            =   3480
         MaxLength       =   100
         TabIndex        =   15
         Text            =   "Text1"
         Top             =   2640
         Width           =   5175
      End
      Begin VB.TextBox FloatText1 
         Alignment       =   1  'Right Justify
         ForeColor       =   &H000000C0&
         Height          =   285
         Left            =   9960
         Locked          =   -1  'True
         TabIndex        =   9
         TabStop         =   0   'False
         Text            =   "0.00"
         Top             =   2640
         Width           =   1455
      End
      Begin MSDBGrid.DBGrid DBGrid2 
         Height          =   1215
         Left            =   120
         OleObjectBlob   =   "PagosVs.frx":D854
         TabIndex        =   17
         Top             =   480
         Width           =   8895
      End
      Begin MSMask.MaskEdBox DateText2 
         Height          =   300
         Left            =   8880
         TabIndex        =   13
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
         Left            =   240
         TabIndex        =   42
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
         Left            =   8880
         TabIndex        =   41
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
         Left            =   9960
         TabIndex        =   37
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
         Left            =   9000
         TabIndex        =   36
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
         Left            =   4560
         TabIndex        =   35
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
         Left            =   2880
         TabIndex        =   34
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
         TabIndex        =   33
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
         TabIndex        =   32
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
         Left            =   2880
         TabIndex        =   20
         Top             =   2640
         Width           =   495
      End
   End
   Begin VB.Frame Frame3D1 
      Height          =   3500
      Left            =   0
      TabIndex        =   21
      Top             =   600
      Visible         =   0   'False
      Width           =   11730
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
         Left            =   4320
         Picture         =   "PagosVs.frx":ED82
         Style           =   1  'Graphical
         TabIndex        =   45
         ToolTipText     =   "OK"
         Top             =   1560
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
         Left            =   4320
         Picture         =   "PagosVs.frx":F30C
         Style           =   1  'Graphical
         TabIndex        =   46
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
         Left            =   4320
         Picture         =   "PagosVs.frx":F896
         Style           =   1  'Graphical
         TabIndex        =   47
         ToolTipText     =   "Agregar"
         Top             =   360
         Width           =   735
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
         ForeColor       =   &H00008000&
         Height          =   285
         Left            =   3720
         Locked          =   -1  'True
         TabIndex        =   43
         TabStop         =   0   'False
         Text            =   "0.00"
         Top             =   2520
         Width           =   1365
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
         Left            =   2160
         TabIndex        =   6
         Text            =   "0.00"
         Top             =   2520
         Width           =   1305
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
         TabIndex        =   5
         Text            =   "0"
         Top             =   2520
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
         Left            =   1320
         Locked          =   -1  'True
         TabIndex        =   7
         Text            =   "0.00"
         Top             =   3000
         Width           =   1155
      End
      Begin VB.TextBox FloatText2 
         Alignment       =   1  'Right Justify
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   3720
         Locked          =   -1  'True
         TabIndex        =   8
         TabStop         =   0   'False
         Text            =   "0.00"
         Top             =   3000
         Width           =   1365
      End
      Begin MSDBGrid.DBGrid DBGrid3 
         Height          =   1815
         Left            =   120
         OleObjectBlob   =   "PagosVs.frx":FE20
         TabIndex        =   27
         Top             =   480
         Width           =   4005
      End
      Begin MSDBGrid.DBGrid DBGrid1 
         Height          =   2895
         Left            =   5280
         OleObjectBlob   =   "PagosVs.frx":111A2
         TabIndex        =   30
         TabStop         =   0   'False
         Top             =   480
         Width           =   6285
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
         Left            =   4200
         TabIndex        =   44
         Top             =   2280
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
         Left            =   5280
         TabIndex        =   31
         Top             =   240
         Width           =   6285
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00FFFFFF&
         X1              =   120
         X2              =   5040
         Y1              =   2880
         Y2              =   2880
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
         Left            =   1440
         TabIndex        =   29
         Top             =   2520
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
         TabIndex        =   28
         Top             =   2520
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
         TabIndex        =   26
         Top             =   240
         Width           =   4005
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
         Left            =   2640
         TabIndex        =   24
         Top             =   3000
         Width           =   945
      End
      Begin VB.Label Label25 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Pagado A cta."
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
         TabIndex        =   23
         Top             =   3000
         Width           =   1020
      End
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
      Top             =   150
      Width           =   5655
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
      TabIndex        =   25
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
      TabIndex        =   19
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
      TabIndex        =   18
      Top             =   150
      Width           =   600
   End
End
Attribute VB_Name = "PagosVs"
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
    DB.Execute "Delete from [CTA CTE PRV] where DOC = 'RE' and [NRO-PAGO] = " & IntText1
    'Borro ACP y NC
    If borra1 = "SI" Then
        DB.Execute "Delete * from [CTA CTE PRV] where [NRO-DEUDA] = " & Mov("Nro-a-Cta") & " and DOC = 'ACP'"
    End If
    If borra2 = "SI" Then
        DB.Execute "Delete * from [CTA CTE PRV] where [NRO-DEUDA] = " & Mov("Nro-NC") & " and DOC = 'NC'"
    End If
    'Borro Movimientos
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

Private Sub LimpioVal()
    Combo6.Text = "": Combo6.Tag = ""
    Text10 = ""
    Text11 = ""
    BorroFechaL DateText2
    Text9 = ADecimal(gbSepDec, 0)
    Combo6.Enabled = False
    Text10.Enabled = False
    Text11.Enabled = False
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



Private Sub Combo12_GotFocus()
    Foco Combo12
End Sub

Private Sub Combo12_KeyPress(KeyAscii As Integer)
    If Alta Then
        If KeyAscii = 13 Then
            BCombo Me, Combo12, "Proveedores", "Razon-Social", "Codigo", 2, "", Prov
            If Combo12.Tag <> "" Then
                TraigoPdtes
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












Private Sub Combo6_GotFocus()
    Foco Combo6
End Sub


Private Sub Combo6_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Fil = "CLASE <> 'XC' and CLASE <> 'XP' and CLASE <> 'RGC' and CLASE <> 'RGP'"
        BCombo Me, Combo6, "Carteras", "Descripcion", "Codigo", 2, Format$(Fil), Cart
        If Combo6.Tag <> "" Then
            Text9 = ADecimal(gbSepDec, CDbl(FloatText2.Text) - CDbl(FloatText1.Text))
            Text10.SetFocus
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
        ValidoDatos
        If EncontroVal = 0 Then Grabo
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


Private Sub FloatText4_GotFocus()
    Antes = CDbl(FloatText4)
End Sub

Private Sub FloatText4_KeyPress(KeyAscii As Integer)
    If Alta Then
        If KeyAscii = 13 Then
            If IsNumeric(FloatText4) Then
                'Resto por si ya había ingresado
                FloatText2.Text = ADecimal(gbSepDec, CDbl(FloatText2.Text) - Antes + CDbl(FloatText4.Text))
                    Command3D5.SetFocus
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
        Exit Sub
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
    Limpio
    
    Permiso = qPermisos(ByVal gbNivel, "PRV06")
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Erase Matriz1
    Erase Matriz2
End Sub

Private Sub LlenoGrid1()
    Text2 = 0
    mFils1 = -1
    mCols1 = 10
    Erase Matriz1
    xCons = "Cbtes Vs Pdtes Prv"
    Set Qry = DB.QueryDefs(xCons)
    'Le pongo * como prueba
    'Qry!Prov = Combo12.Tag
    Qry!Prov = "*"
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)

    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils1 = Snp.RecordCount
        ReDim Matriz1(mCols1, mFils1)
        For F = 0 To mFils1 - 1
            Matriz1(0, F) = F + 1
            Matriz1(1, F) = Snp("Nro-Deuda")
            Matriz1(2, F) = Snp("Doc")
            If Snp("Comprobante") = "" Then
                Matriz1(3, F) = Snp("Letra") & " " & Format(Snp("Sucursal"), "0000") & "-" & Format(Snp("Nro-Fac"), "00000000")
            Else
                Matriz1(3, F) = Snp("Comprobante")
            End If
            Matriz1(4, F) = Snp("Fecha")
            Matriz1(5, F) = Snp("Fecha-Vto")
            Matriz1(6, F) = Snp("Razon-Social")
            Matriz1(7, F) = Snp("Detalle")
            Matriz1(8, F) = ADecimal(gbSepDec, Snp("Saldo"))
            Matriz1(9, F) = Snp("Proveedor")
            Text2.Text = CDbl(Text2.Text) + CDbl(Snp("Saldo"))
            If F <> mFils1 - 1 Then Snp.MoveNext
        Next F
    End If
    Text2 = ADecimal(gbSepDec, Text2)
    DBGrid1.Refresh
End Sub

Private Sub LlenoGrid3()
    mFils3 = -1
    mCols3 = 8
    Erase Matriz3
    Set Snp = Nothing
    xCons = "Cbtes Vs Cancelados Prv"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Pago = IntText1
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils3 = Snp.RecordCount
        ReDim Matriz3(mCols3, mFils3)
        For F = 0 To mFils3 - 1
            Matriz3(0, F) = F + 1
            Matriz3(1, F) = Snp("Registros Pagos Vs Prv.Nro-Deuda")
            Matriz3(2, F) = Snp("Doc")
            Matriz3(3, F) = Snp("NIm")
            Matriz3(4, F) = Snp("Fecha")
            Matriz3(5, F) = ADecimal(gbSepDec, Snp("Cancelado"))
            Matriz3(6, F) = Snp("Razon-Social")
            Matriz3(7, F) = Snp("Proveedor")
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
            'Matriz2(6, F) = SnpVal("Cuentas Contables.Descripcion")
            'Matriz2(7, F) = SnpVal("Cta-Contable")
            Matriz2(8, F) = ADecimal(gbSepDec, SnpVal("Creditos"))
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
    'Pago a cuenta
    If CDbl(FloatText4.Text) <> 0 Then GraboAC
    'Movimientos
    GraboMov
    'Cta. Cte.
    GraboCC
    '-----------------------------------------------------------
    MsgBox "PAGO Nº : " & Trim(IntText1), 64, "GRABACION OK"
    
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
    CtaCte("Proveedor") = Combo12.Tag
    CtaCte("Fecha") = DateText1
    CtaCte("Debitos") = CDbl(FloatText4)        '???
    CtaCte("Importe") = CDbl(FloatText4) * (-1)  '???
    CtaCte("Saldo") = CDbl(FloatText4) * (-1)    '???
    CtaCte("Doc") = "ACP"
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
                'Actualizo saldo
                CtaCte.Edit
                Sdo = CtaCte("Saldo")
                Sdo = Sdo - CDbl(Matriz3(5, k))
                CtaCte("Saldo") = ADecimal(gbSepDec, Sdo)
                CtaCte.Update
                'Registro pago
                CtaCte.AddNew
                CtaCte("Nro-Deuda") = Matriz3(1, k)
                CtaCte("Proveedor") = Matriz3(7, k)       'Combo12.Tag
                CtaCte("Nro-Pago") = IntText1
                CtaCte("Referencia") = Trim(Text3)
                CtaCte("Fecha") = DateText1
                CtaCte("Importe") = CDbl(Matriz3(5, k)) * (-1)   '???????????????
                CtaCte("Saldo") = 0
                CtaCte("Doc") = "RE"
                CtaCte.Update
            End If
        End If
        
        'Grabo importe neto del Recibo (antes único, ahora uno por proveedor)
        CtaCte.Index = "Pago+Tipo"
        CtaCte.Seek "=", IntText1, "V", Matriz3(7, k)
        If CtaCte.NoMatch Then
            'No existe el recibo
            CtaCte.AddNew
            CtaCte("Proveedor") = Matriz3(7, k)
            CtaCte("Nro-Pago") = IntText1
            CtaCte("Tipo-Prv") = "V"
            CtaCte("Referencia") = Trim(Text3)
            CtaCte("Fecha") = DateText1
            CtaCte("Debitos") = CDbl(Matriz3(5, k))   'antes cdbl(FloatText2) - cdbl(FloatText4)
            CtaCte("Importe") = 0
            CtaCte("Saldo") = 0
            CtaCte("Doc") = "RE"
            CtaCte.Update
        Else
            'Ya pagó otro cbte. del mismo proveedor
            CtaCte.Edit
            Pagado = CtaCte("Debitos") + CDbl(Matriz3(5, k))
            CtaCte("Debitos") = Pagado
            CtaCte.Update
        End If
    Next k
End Sub

Private Sub GraboMov()
    '-------------- Cabecera
    Mov.AddNew
    Mov("Tipo") = "PAGO"
    Mov("Numero") = IntText1
    Mov("Fecha") = DateText1
    Mov("Proveedor") = Combo12.Tag
    Mov("Detalle") = Trim(Text1.Text)
    Mov("Nro-OP") = Trim(Text3.Text)
    Mov("Neto") = FloatText2.Text
    If CDbl(FloatText4) <> 0 Then
        'Grabo el # Deuda del registro A Cta. y el importe
        Mov("Nro-a-Cta") = ContAC
        Mov("Importe-a-Cta") = CDbl(FloatText4)
        Mov("Cuenta-a-Cta") = "1100000"
    End If
    Mov.Update
    '-------------- ACP
    If CDbl(FloatText4) <> 0 Then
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
        ItMov("Fecha") = DateText1
        ItMov("Debitos") = FloatText4
        ItMov("Importe") = CDbl(FloatText4) * (-1)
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
                Combo12.Text = "VARIOS"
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


Private Sub Limpio()
    Text2 = 0
    mFils1 = -1
    mCols1 = 10
    Erase Matriz1
    DBGrid1.Refresh
    mFils2 = -1
    mCols2 = 9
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
    '-----------
    Text7 = ADecimal(gbSepDec, 0)
    mFils3 = -1
    mCols3 = 8
    Erase Matriz3
    DBGrid3.Refresh
    LimpioIt
    LimpioVal
    AgrBut.Enabled = False
    AgrBut2.Enabled = False
    BorBut.Enabled = False
    BorBut2.Enabled = False
    Frame1.Visible = False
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
    Traigo Me, Prov, "Codigo", Mov("Proveedor"), "Razon-Social", Combo12
    If Mov("Proveedor") <> "" Then Combo12.Tag = Mov("Proveedor")
    If Mov("Nro-OP") <> "" Then Text3 = Mov("Nro-OP")
    If Mov("Detalle") <> "" Then Text1 = Mov("Detalle")
    If Mov("Neto") <> "" Then
        FloatText2.Text = ADecimal(gbSepDec, Mov("Neto"))
        FloatText1.Text = ADecimal(gbSepDec, Mov("Neto"))
    End If
    If Mov("Importe-a-Cta") <> "" Then FloatText4.Text = ADecimal(gbSepDec, Mov("Importe-a-Cta"))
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
                    Text5 = Matriz1(8, X)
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


Private Sub Text5_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text5) Then
            X = Val(Text4) - 1    '# ítem
            'Chequeo importe
            If Abs(CDbl(Text5)) > Abs(CDbl(Matriz1(8, X))) Then Text5 = Matriz1(8, X)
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
            Matriz3(6, mFils3 - 1) = Matriz1(6, X)
            Matriz3(7, mFils3 - 1) = Matriz1(9, X)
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
                Matriz2(3, mFils2 - 1) = Text10.Text
                Matriz2(4, mFils2 - 1) = Text11.Text
                If IsDate(DateText2.Text) Then Matriz2(5, mFils2 - 1) = DateText2.Text
              '  Matriz2(6, mFils2 - 1) = Combo4.Text
              '  Matriz2(7, mFils2 - 1) = Combo4.Tag
                Matriz2(8, mFils2 - 1) = Text9.Text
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


