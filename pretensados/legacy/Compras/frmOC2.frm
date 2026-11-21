VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#4.6#0"; "CRYSTL32.OCX"
Begin VB.Form frmOC2 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Orden de Compra 2"
   ClientHeight    =   7665
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8580
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7665
   ScaleWidth      =   8580
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCons 
      Caption         =   "C&onsultar"
      Height          =   735
      Left            =   240
      Picture         =   "frmOC2.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   84
      Top             =   6840
      Width           =   975
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   3120
      Top             =   6960
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   262150
      DiscardSavedData=   -1  'True
   End
   Begin VB.CommandButton cmdImp 
      Caption         =   "&Imprimir OC"
      Height          =   735
      Left            =   7320
      Picture         =   "frmOC2.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   30
      ToolTipText     =   "Imprimir OC"
      Top             =   6840
      Width           =   975
   End
   Begin VB.CommandButton cmdElim 
      Caption         =   "&Eliminar"
      Height          =   735
      Left            =   6360
      Picture         =   "frmOC2.frx":1004
      Style           =   1  'Graphical
      TabIndex        =   29
      Top             =   6840
      Width           =   975
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6495
      Left            =   240
      TabIndex        =   31
      Top             =   240
      Width           =   8055
      _ExtentX        =   14208
      _ExtentY        =   11456
      _Version        =   327680
      Style           =   1
      Tab             =   1
      TabHeight       =   520
      TabCaption(0)   =   "Datos Generales"
      TabPicture(0)   =   "frmOC2.frx":130E
      Tab(0).ControlCount=   42
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "Label8"
      Tab(0).Control(0).Enabled=   -1  'True
      Tab(0).Control(1)=   "Label7"
      Tab(0).Control(1).Enabled=   -1  'True
      Tab(0).Control(2)=   "Label6"
      Tab(0).Control(2).Enabled=   -1  'True
      Tab(0).Control(3)=   "Label5"
      Tab(0).Control(3).Enabled=   -1  'True
      Tab(0).Control(4)=   "Label4"
      Tab(0).Control(4).Enabled=   -1  'True
      Tab(0).Control(5)=   "Label3"
      Tab(0).Control(5).Enabled=   -1  'True
      Tab(0).Control(6)=   "Label2"
      Tab(0).Control(6).Enabled=   -1  'True
      Tab(0).Control(7)=   "Label1"
      Tab(0).Control(7).Enabled=   -1  'True
      Tab(0).Control(8)=   "Label13"
      Tab(0).Control(8).Enabled=   -1  'True
      Tab(0).Control(9)=   "Label12"
      Tab(0).Control(9).Enabled=   -1  'True
      Tab(0).Control(10)=   "Label11"
      Tab(0).Control(10).Enabled=   -1  'True
      Tab(0).Control(11)=   "Label10"
      Tab(0).Control(11).Enabled=   -1  'True
      Tab(0).Control(12)=   "Label9"
      Tab(0).Control(12).Enabled=   -1  'True
      Tab(0).Control(13)=   "Label15"
      Tab(0).Control(13).Enabled=   -1  'True
      Tab(0).Control(14)=   "Label14"
      Tab(0).Control(14).Enabled=   -1  'True
      Tab(0).Control(15)=   "lblNew"
      Tab(0).Control(15).Enabled=   -1  'True
      Tab(0).Control(16)=   "Line1"
      Tab(0).Control(16).Enabled=   -1  'True
      Tab(0).Control(17)=   "lblStatus"
      Tab(0).Control(17).Enabled=   -1  'True
      Tab(0).Control(18)=   "Label30"
      Tab(0).Control(18).Enabled=   -1  'True
      Tab(0).Control(19)=   "Label31"
      Tab(0).Control(19).Enabled=   -1  'True
      Tab(0).Control(20)=   "Label32"
      Tab(0).Control(20).Enabled=   -1  'True
      Tab(0).Control(21)=   "DateC"
      Tab(0).Control(21).Enabled=   -1  'True
      Tab(0).Control(22)=   "DateV"
      Tab(0).Control(22).Enabled=   -1  'True
      Tab(0).Control(23)=   "DateA"
      Tab(0).Control(23).Enabled=   -1  'True
      Tab(0).Control(24)=   "DateR"
      Tab(0).Control(24).Enabled=   -1  'True
      Tab(0).Control(25)=   "DateE"
      Tab(0).Control(25).Enabled=   -1  'True
      Tab(0).Control(26)=   "Text9"
      Tab(0).Control(26).Enabled=   -1  'True
      Tab(0).Control(27)=   "Text8"
      Tab(0).Control(27).Enabled=   -1  'True
      Tab(0).Control(28)=   "Text7"
      Tab(0).Control(28).Enabled=   -1  'True
      Tab(0).Control(29)=   "Text6"
      Tab(0).Control(29).Enabled=   -1  'True
      Tab(0).Control(30)=   "Text5"
      Tab(0).Control(30).Enabled=   -1  'True
      Tab(0).Control(31)=   "Text4"
      Tab(0).Control(31).Enabled=   -1  'True
      Tab(0).Control(32)=   "Text3"
      Tab(0).Control(32).Enabled=   -1  'True
      Tab(0).Control(33)=   "Text1"
      Tab(0).Control(33).Enabled=   -1  'True
      Tab(0).Control(34)=   "Combo1"
      Tab(0).Control(34).Enabled=   -1  'True
      Tab(0).Control(35)=   "Text10"
      Tab(0).Control(35).Enabled=   -1  'True
      Tab(0).Control(36)=   "Combo2"
      Tab(0).Control(36).Enabled=   -1  'True
      Tab(0).Control(37)=   "Frame3"
      Tab(0).Control(37).Enabled=   -1  'True
      Tab(0).Control(38)=   "Check1"
      Tab(0).Control(38).Enabled=   -1  'True
      Tab(0).Control(39)=   "Text22"
      Tab(0).Control(39).Enabled=   -1  'True
      Tab(0).Control(40)=   "Text23"
      Tab(0).Control(40).Enabled=   -1  'True
      Tab(0).Control(41)=   "Text24"
      Tab(0).Control(41).Enabled=   -1  'True
      TabCaption(1)   =   "Detalle de la OC"
      TabPicture(1)   =   "frmOC2.frx":132A
      Tab(1).ControlCount=   6
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "Frame2"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "Frame1"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "Command1"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "Command2"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).Control(4)=   "DBGrid1"
      Tab(1).Control(4).Enabled=   0   'False
      Tab(1).Control(5)=   "Command3"
      Tab(1).Control(5).Enabled=   0   'False
      TabCaption(2)   =   "Observaciones"
      TabPicture(2)   =   "frmOC2.frx":1346
      Tab(2).ControlCount=   8
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Label16"
      Tab(2).Control(0).Enabled=   -1  'True
      Tab(2).Control(1)=   "Label33"
      Tab(2).Control(1).Enabled=   -1  'True
      Tab(2).Control(2)=   "Label34"
      Tab(2).Control(2).Enabled=   -1  'True
      Tab(2).Control(3)=   "Label35"
      Tab(2).Control(3).Enabled=   -1  'True
      Tab(2).Control(4)=   "Text11"
      Tab(2).Control(4).Enabled=   -1  'True
      Tab(2).Control(5)=   "Text25"
      Tab(2).Control(5).Enabled=   -1  'True
      Tab(2).Control(6)=   "Text26"
      Tab(2).Control(6).Enabled=   -1  'True
      Tab(2).Control(7)=   "Text27"
      Tab(2).Control(7).Enabled=   -1  'True
      Begin VB.CommandButton Command3 
         Height          =   615
         Left            =   1320
         Picture         =   "frmOC2.frx":1362
         Style           =   1  'Graphical
         TabIndex        =   88
         ToolTipText     =   "Modificar ítem"
         Top             =   5760
         Width           =   615
      End
      Begin VB.TextBox Text27 
         Height          =   285
         Left            =   -69720
         TabIndex        =   51
         Text            =   "Text27"
         Top             =   5400
         Width           =   2415
      End
      Begin VB.TextBox Text26 
         Height          =   285
         Left            =   -72240
         TabIndex        =   50
         Text            =   "Text26"
         Top             =   5400
         Width           =   2415
      End
      Begin VB.TextBox Text25 
         Height          =   285
         Left            =   -74640
         TabIndex        =   49
         Text            =   "Text25"
         Top             =   5400
         Width           =   2295
      End
      Begin MSDBGrid.DBGrid DBGrid1 
         Height          =   3615
         Left            =   120
         OleObjectBlob   =   "frmOC2.frx":166C
         TabIndex        =   63
         Top             =   600
         Width           =   7815
      End
      Begin VB.CommandButton Command2 
         Height          =   615
         Left            =   720
         Picture         =   "frmOC2.frx":2D5E
         Style           =   1  'Graphical
         TabIndex        =   79
         ToolTipText     =   "Borrar ítem"
         Top             =   5760
         Width           =   615
      End
      Begin VB.CommandButton Command1 
         Height          =   615
         Left            =   120
         Picture         =   "frmOC2.frx":31A0
         Style           =   1  'Graphical
         TabIndex        =   80
         ToolTipText     =   "Agregar ítem"
         Top             =   5760
         Width           =   615
      End
      Begin VB.TextBox Text24 
         Height          =   285
         Left            =   -69480
         Locked          =   -1  'True
         TabIndex        =   77
         Text            =   "Text24"
         Top             =   3000
         Width           =   2295
      End
      Begin VB.TextBox Text23 
         Height          =   285
         Left            =   -73920
         Locked          =   -1  'True
         TabIndex        =   75
         Text            =   "Text23"
         Top             =   2640
         Width           =   3735
      End
      Begin VB.TextBox Text22 
         Height          =   285
         Left            =   -73920
         Locked          =   -1  'True
         TabIndex        =   73
         Text            =   "Text22"
         Top             =   3000
         Width           =   3735
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Imprimir OC"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   -68640
         TabIndex        =   72
         Top             =   3960
         Width           =   1215
      End
      Begin VB.Frame Frame3 
         Height          =   1575
         Left            =   -70560
         TabIndex        =   65
         Top             =   4440
         Width           =   3375
         Begin VB.TextBox Text21 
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
            ForeColor       =   &H00008000&
            Height          =   285
            Left            =   1560
            Locked          =   -1  'True
            TabIndex        =   70
            Text            =   "Text21"
            Top             =   1080
            Width           =   1575
         End
         Begin VB.TextBox Text20 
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
            ForeColor       =   &H00404040&
            Height          =   285
            Left            =   1560
            Locked          =   -1  'True
            TabIndex        =   68
            Text            =   "Text20"
            Top             =   720
            Width           =   1575
         End
         Begin VB.TextBox Text19 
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
            ForeColor       =   &H00404040&
            Height          =   285
            Left            =   1560
            Locked          =   -1  'True
            TabIndex        =   66
            Text            =   "Text19"
            Top             =   360
            Width           =   1575
         End
         Begin VB.Label Label29 
            AutoSize        =   -1  'True
            Caption         =   "Total Neto"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   360
            TabIndex        =   71
            Top             =   1080
            Width           =   750
         End
         Begin VB.Label Label28 
            AutoSize        =   -1  'True
            Caption         =   "Total IVA"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   360
            TabIndex        =   69
            Top             =   720
            Width           =   660
         End
         Begin VB.Label Label27 
            AutoSize        =   -1  'True
            Caption         =   "Total OC"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   360
            TabIndex        =   67
            Top             =   360
            Width           =   630
         End
      End
      Begin VB.Frame Frame1 
         Height          =   1575
         Left            =   120
         TabIndex        =   53
         Top             =   4200
         Width           =   7815
         Begin VB.TextBox Text17 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   5400
            TabIndex        =   24
            Text            =   "Text17"
            Top             =   1080
            Width           =   1215
         End
         Begin VB.TextBox Text16 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   4320
            Locked          =   -1  'True
            TabIndex        =   23
            Text            =   "Text16"
            Top             =   1080
            Width           =   975
         End
         Begin VB.TextBox Text15 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   3480
            TabIndex        =   22
            Text            =   "Text15"
            Top             =   1080
            Width           =   735
         End
         Begin VB.TextBox Text14 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2040
            Locked          =   -1  'True
            TabIndex        =   21
            Text            =   "Text14"
            Top             =   1080
            Width           =   1335
         End
         Begin VB.TextBox Text13 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   840
            TabIndex        =   20
            Text            =   "Text13"
            Top             =   1080
            Width           =   1095
         End
         Begin VB.TextBox Text2 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   120
            TabIndex        =   19
            Text            =   "Text2"
            Top             =   1080
            Width           =   615
         End
         Begin VB.ComboBox Combo3 
            Height          =   315
            Left            =   6720
            Sorted          =   -1  'True
            TabIndex        =   18
            Text            =   "Combo3"
            Top             =   480
            Width           =   975
         End
         Begin VB.TextBox Text12 
            Height          =   285
            Left            =   120
            TabIndex        =   16
            Text            =   "Text12"
            Top             =   480
            Width           =   5175
         End
         Begin VB.CommandButton cmdNO 
            Height          =   375
            Left            =   7200
            Picture         =   "frmOC2.frx":34AA
            Style           =   1  'Graphical
            TabIndex        =   26
            ToolTipText     =   "Borrar ítem"
            Top             =   960
            Width           =   375
         End
         Begin VB.CommandButton cmdSI 
            Height          =   375
            Left            =   6840
            Picture         =   "frmOC2.frx":37B4
            Style           =   1  'Graphical
            TabIndex        =   25
            ToolTipText     =   "Agregar ítem"
            Top             =   960
            Width           =   375
         End
         Begin MSMask.MaskEdBox DateRec 
            Height          =   285
            Left            =   5400
            TabIndex        =   17
            Top             =   480
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   503
            _Version        =   327680
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label Label26 
            AutoSize        =   -1  'True
            Caption         =   "Fec. Recepción"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   5400
            TabIndex        =   62
            Top             =   240
            Width           =   1140
         End
         Begin VB.Label Label25 
            AutoSize        =   -1  'True
            Caption         =   "Total Neto"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   5520
            TabIndex        =   61
            Top             =   840
            Width           =   750
         End
         Begin VB.Label Label24 
            AutoSize        =   -1  'True
            Caption         =   "Tot.IVA"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   4440
            TabIndex        =   60
            Top             =   840
            Width           =   540
         End
         Begin VB.Label Label23 
            AutoSize        =   -1  'True
            Caption         =   "% IVA"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   3600
            TabIndex        =   59
            Top             =   840
            Width           =   420
         End
         Begin VB.Label Label22 
            AutoSize        =   -1  'True
            Caption         =   "Pcio. Total"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   2280
            TabIndex        =   58
            Top             =   840
            Width           =   765
         End
         Begin VB.Label Label21 
            AutoSize        =   -1  'True
            Caption         =   "Pcio. Unitario"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   960
            TabIndex        =   57
            Top             =   840
            Width           =   945
         End
         Begin VB.Label Label20 
            AutoSize        =   -1  'True
            Caption         =   "Cantidad"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   120
            TabIndex        =   56
            Top             =   840
            Width           =   630
         End
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
            Caption         =   "Unidad"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   6720
            TabIndex        =   55
            Top             =   240
            Width           =   510
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            Caption         =   "Producto"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   120
            TabIndex        =   54
            Top             =   240
            Width           =   645
         End
      End
      Begin VB.TextBox Text11 
         Height          =   3555
         Left            =   -74640
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   48
         Text            =   "frmOC2.frx":3ABE
         Top             =   1080
         Width           =   7335
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Left            =   -74760
         Sorted          =   -1  'True
         TabIndex        =   14
         Text            =   "Combo2"
         Top             =   4920
         Width           =   3855
      End
      Begin VB.TextBox Text10 
         Height          =   285
         Left            =   -74760
         TabIndex        =   15
         Text            =   "Text10"
         Top             =   5640
         Width           =   3855
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Left            =   -73920
         Sorted          =   -1  'True
         TabIndex        =   7
         Text            =   "Combo1"
         Top             =   2280
         Width           =   6735
      End
      Begin VB.TextBox Text1 
         Height          =   285
         Left            =   -69480
         Locked          =   -1  'True
         TabIndex        =   8
         Text            =   "Text1"
         Top             =   2640
         Width           =   2295
      End
      Begin VB.TextBox Text3 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   -73920
         Locked          =   -1  'True
         TabIndex        =   0
         Text            =   "Text3"
         Top             =   840
         Width           =   615
      End
      Begin VB.TextBox Text4 
         Height          =   285
         Left            =   -73200
         Locked          =   -1  'True
         TabIndex        =   1
         Text            =   "Text4"
         Top             =   840
         Width           =   4455
      End
      Begin VB.TextBox Text5 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   -67800
         Locked          =   -1  'True
         TabIndex        =   2
         Text            =   "Text5"
         Top             =   840
         Width           =   615
      End
      Begin VB.TextBox Text6 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   -73920
         Locked          =   -1  'True
         TabIndex        =   3
         Text            =   "Text6"
         Top             =   1320
         Width           =   615
      End
      Begin VB.TextBox Text7 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   -72120
         TabIndex        =   4
         Text            =   "Text7"
         Top             =   1320
         Width           =   615
      End
      Begin VB.TextBox Text8 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   -70320
         Locked          =   -1  'True
         TabIndex        =   5
         Text            =   "Text8"
         Top             =   1320
         Width           =   615
      End
      Begin VB.TextBox Text9 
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
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   -68640
         TabIndex        =   6
         Text            =   "Text9"
         Top             =   1320
         Width           =   1455
      End
      Begin MSMask.MaskEdBox DateE 
         Height          =   285
         Left            =   -73920
         TabIndex        =   9
         Top             =   3600
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   503
         _Version        =   327680
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox DateR 
         Height          =   285
         Left            =   -71280
         TabIndex        =   10
         Top             =   3600
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   503
         _Version        =   327680
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox DateA 
         Height          =   285
         Left            =   -68640
         TabIndex        =   11
         Top             =   3600
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   503
         _Version        =   327680
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox DateV 
         Height          =   285
         Left            =   -73920
         TabIndex        =   12
         Top             =   3960
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   503
         _Version        =   327680
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox DateC 
         Height          =   285
         Left            =   -71280
         TabIndex        =   13
         Top             =   3960
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   503
         _Version        =   327680
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Frame Frame2 
         Height          =   615
         Left            =   2400
         TabIndex        =   81
         Top             =   5760
         Width           =   975
         Begin VB.TextBox Text18 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   360
            TabIndex        =   82
            Text            =   "Text18"
            Top             =   240
            Width           =   495
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            Caption         =   "#"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   120
            TabIndex        =   83
            Top             =   240
            Width           =   105
         End
      End
      Begin VB.Label Label35 
         AutoSize        =   -1  'True
         Caption         =   "Autorizó"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -69840
         TabIndex        =   87
         Top             =   5160
         Width           =   570
      End
      Begin VB.Label Label34 
         AutoSize        =   -1  'True
         Caption         =   "Retiró"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -72240
         TabIndex        =   86
         Top             =   5160
         Width           =   420
      End
      Begin VB.Label Label33 
         AutoSize        =   -1  'True
         Caption         =   "Confeccionó"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -74640
         TabIndex        =   85
         Top             =   5160
         Width           =   900
      End
      Begin VB.Label Label32 
         AutoSize        =   -1  'True
         Caption         =   "Local.:"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -70080
         TabIndex        =   78
         Top             =   3000
         Width           =   480
      End
      Begin VB.Label Label31 
         AutoSize        =   -1  'True
         Caption         =   "Dirección"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -74760
         TabIndex        =   76
         Top             =   3000
         Width           =   675
      End
      Begin VB.Label Label30 
         AutoSize        =   -1  'True
         Caption         =   "CUIT"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -70080
         TabIndex        =   74
         Top             =   2640
         Width           =   375
      End
      Begin VB.Label lblStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "OC EMITIDA"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   195
         Left            =   -68280
         TabIndex        =   64
         Top             =   480
         Visible         =   0   'False
         Width           =   1110
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00808080&
         X1              =   -74760
         X2              =   -67200
         Y1              =   1920
         Y2              =   1920
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         Caption         =   "Observaciones"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -74640
         TabIndex        =   52
         Top             =   720
         Width           =   1065
      End
      Begin VB.Label lblNew 
         AutoSize        =   -1  'True
         Caption         =   "[ NUEVA OC ]"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   195
         Left            =   -68880
         TabIndex        =   47
         Top             =   0
         Width           =   1200
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         Caption         =   "Condición de Compra"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -74760
         TabIndex        =   46
         Top             =   4680
         Width           =   1515
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         Caption         =   "Forma de Pago"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -74760
         TabIndex        =   45
         Top             =   5400
         Width           =   1080
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Emisión"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -74760
         TabIndex        =   44
         Top             =   3600
         Width           =   540
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Recepción"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -72240
         TabIndex        =   43
         Top             =   3600
         Width           =   780
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Aprobación"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -69600
         TabIndex        =   42
         Top             =   3600
         Width           =   810
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "Vigencia"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -74760
         TabIndex        =   41
         Top             =   3960
         Width           =   615
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "Cierre"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -72240
         TabIndex        =   40
         Top             =   3960
         Width           =   405
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Proveedor"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -74760
         TabIndex        =   39
         Top             =   2280
         Width           =   735
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Tipo IVA"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -74760
         TabIndex        =   38
         Top             =   2640
         Width           =   615
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Empresa"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -74760
         TabIndex        =   37
         Top             =   840
         Width           =   615
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Sucursal"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -68640
         TabIndex        =   36
         Top             =   840
         Width           =   615
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Cbte."
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -74760
         TabIndex        =   35
         Top             =   1320
         Width           =   735
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Grupo Cbte."
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -73080
         TabIndex        =   34
         Top             =   1320
         Width           =   855
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Letra Cbte."
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -71280
         TabIndex        =   33
         Top             =   1320
         Width           =   780
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Nro. Cbte."
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -69480
         TabIndex        =   32
         Top             =   1320
         Width           =   720
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&Cancelar"
      Height          =   735
      Left            =   5400
      Picture         =   "frmOC2.frx":3AC7
      Style           =   1  'Graphical
      TabIndex        =   28
      Top             =   6840
      Width           =   975
   End
   Begin VB.CommandButton cmdGuard 
      Caption         =   "&Guardar"
      Height          =   735
      Left            =   4440
      Picture         =   "frmOC2.frx":3F09
      Style           =   1  'Graphical
      TabIndex        =   27
      Top             =   6840
      Width           =   975
   End
End
Attribute VB_Name = "frmOC2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim tbProv As Recordset
Dim tbFPago As Recordset
Dim tbUnid As Recordset
Dim tbOC As Recordset
Dim tbOCI As Recordset
Dim tbImp As Recordset
Dim Op As String * 1
Private sw As cls_NumSpanishWord
'Private Const Moneda = "Pesos"
Private Const Moneda = ""

Dim Permiso As String
Private Sub ActualizarTotales()
    Text14 = Format(Val(Text2) * Val(Text13), "Fixed")
    Text16 = Format(Val(Text14) * Val(Text15) / 100, "Fixed")
    Text17 = Format(Val(Text14) + Val(Text16), "Fixed")
End Sub

Private Sub AgregarItem()
    If mFils = -1 Then mFils = 0
    mFils = mFils + 1
    ReDim Preserve Matriz(10, mFils)
    
    If DateRec.ClipText <> "" Then
        fr = DateRec.Text
    Else
        fr = ""
    End If
    
    Matriz(0, mFils - 1) = mFils
    Matriz(1, mFils - 1) = Text12
    Matriz(2, mFils - 1) = Combo3.Text
    Matriz(3, mFils - 1) = Text2
    Matriz(4, mFils - 1) = Text13
    Matriz(5, mFils - 1) = Text14
    Matriz(6, mFils - 1) = Text15
    Matriz(7, mFils - 1) = Text16
    Matriz(8, mFils - 1) = Text17
    Matriz(9, mFils - 1) = fr
    DBGrid1.Refresh
    Text19 = Format(Val(Text19) + Val(Text14), "Fixed")
    Text20 = Format(Val(Text20) + Val(Text16), "Fixed")
    Text21 = Format(Val(Text21) + Val(Text17), "Fixed")
End Sub

Private Sub BajarItem(F)
    If Matriz(1, F) <> "" Then Text12 = Matriz(1, F)
    If Matriz(2, F) <> "" Then Combo3.Text = Matriz(2, F)
    If Matriz(3, F) <> "" Then Text2 = Matriz(3, F)
    If Matriz(4, F) <> "" Then Text13 = Matriz(4, F)
    If Matriz(5, F) <> "" Then Text14 = Matriz(5, F)
    If Matriz(6, F) <> "" Then Text15 = Matriz(6, F)
    If Matriz(7, F) <> "" Then Text16 = Matriz(7, F)
    If Matriz(8, F) <> "" Then Text17 = Matriz(8, F)
    If IsDate(Matriz(9, F)) Then DateRec = Matriz(9, F)
End Sub

Private Sub EditarItem(Fi)
    If DateRec.ClipText <> "" Then
        fr = DateRec.Text
    Else
        fr = ""
    End If
   
    Matriz(1, Fi) = Text12
    Matriz(2, Fi) = Combo3.Text
    Matriz(3, Fi) = Text2
    Matriz(4, Fi) = Text13
    Matriz(5, Fi) = Text14
    Matriz(6, Fi) = Text15
    Matriz(7, Fi) = Text16
    Matriz(8, Fi) = Text17
    Matriz(9, Fi) = fr
    DBGrid1.Refresh
    Text19 = Format(Val(Text19) + Val(Text14), "Fixed")
    Text20 = Format(Val(Text20) + Val(Text16), "Fixed")
    Text21 = Format(Val(Text21) + Val(Text17), "Fixed")

End Sub

Private Sub Guardar()
    If lblNew.Visible = True Then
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
        
    If lblNew.Visible = True Then
        DB.Execute "Incrementar_OC"
        Set Cont = DB.OpenRecordset("Select ULTIMAOC from CONTADOR_OC")
        If Cont.RecordCount > 0 Then
            Cont.MoveFirst
            Text9.Tag = Cont("UltimaOC")
        Else
            Text9.Tag = 0
        End If
    
        tbOC.AddNew
        tbOC("IdOC") = Text9.Tag
    Else
        tbOC.Index = "Clave"
        tbOC.Seek "=", Text3, Text5, Text6, Text7, Text8, Text9
        If tbOC.NoMatch Then
            MsgBox "La OC no existe", vbCritical
            Exit Sub
        Else
            tbOC.Edit
        End If
    End If
    tbOC("IdEmpresa") = Text3
    tbOC("IdSucursal") = Text5
    tbOC("TipoCbte") = Text6
    tbOC("GrupoCbte") = Text7
    tbOC("LetraCbte") = Text8
    tbOC("NroCbte") = Text9
    tbOC("IdProveedor") = Combo1.Tag
    tbOC("IdStatus") = 1   'Emitida
    tbOC("Fecha") = DateE
    tbOC("IdCondCpra") = Combo2.Tag
    tbOC("Fecha_Vigencia") = DateV
    tbOC("Fecha_Aprobacion") = DateA
    tbOC("Fecha_Recepcion") = DateR
    tbOC("Fecha_Cierre") = DateC
    tbOC("Comentarios") = Text11
    tbOC("FormaPago") = Text10
    tbOC("Importe_Total_OC") = Text19
    tbOC("Importe_Total_IVA") = Text20
'    tbOC ("Porc_Bonif")
'    tbOC ("Imp_Bonif")
    tbOC("Total_Neto") = Text21
    tbOC("Confecciono") = Text25
    tbOC("Retiro") = Text26
    tbOC("Autorizo") = Text27
    tbOC.Update
    
    'ITEMS
    DB.Execute "Delete * from OC_ITEMS where IdOC = " & Text9.Tag
    For F = 0 To mFils - 1
        tbOCI.AddNew
        tbOCI("IdOC") = Text9.Tag
        tbOCI("IdEmpresa") = Text3
        tbOCI("IdSucursal") = Text5
        tbOCI("TipoCbte") = Text6
        tbOCI("GrupoCbte") = Text7
        tbOCI("LetraCbte") = Text8
        tbOCI("NroCbte") = Text9
        tbOCI("Nro_Renglon") = Matriz(0, F)
        tbOCI("Observaciones") = Matriz(1, F)
        tbOCI("IdUnidad") = Matriz(2, F)
        tbOCI("Cantidad") = Matriz(3, F)
        tbOCI("Precio_unitario") = Matriz(4, F)
        tbOCI("Porc_IVA") = Matriz(6, F)
        tbOCI("Imp_IVA") = Matriz(7, F)
        tbOCI("PrecioUnitario_Net") = Matriz(8, F)
        tbOCI("Precio_Total") = Format(Val(Matriz(3, F)) * Val(Matriz(4, F)), "Fixed") 'Cant * Pcio.Unit.
        tbOCI("Precio_Total_Neto") = Val(Matriz(3, F)) * Val(Matriz(4, F)) + Matriz(7, F) ' Pcio.Total + Imp.IVA
'        tbOCI ("Porc_Bonif")
'        tbOCI ("Imp_Bonif")
        tbOCI("IdStatus") = 1
        tbOCI("Fecha_Recepcion") = Matriz(9, F)
        tbOCI.Update
    Next F
    
    If Check1.Value = 1 Then
        cmdImp_Click
    Else
        cmdCancel_Click
    End If
End Sub

Private Sub LimpiarItem()
    Op = ""
    Text12 = ""
    DateRec.Mask = "": DateRec.Text = "": DateRec.Mask = "##/##/####"
    Combo3.Text = "": Combo3.Tag = ""
    Text2 = ""
    Text13 = ""
    Text14 = ""
    Text15 = ""
    Text16 = ""
    Text17 = ""
    cmdSI.Enabled = False
    cmdNO.Enabled = False
    Text18 = ""
End Sub

Private Sub Renumerar()
    For fff = 0 To mFils - 1
        Matriz(0, fff) = fff + 1
    Next fff

    DBGrid1.Refresh
End Sub

Private Sub TraerItems()
    mCols = 10
    mFils = -1
    Erase Matriz
    Set Snp = Nothing
    xCons = "Detalle_OC"
    Set Qry = DB.QueryDefs(xCons)
    Qry!OC = Text9.Tag
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils = Snp.RecordCount
        ReDim Matriz(mCols, mFils)
        For i = 0 To mFils - 1
            Matriz(0, i) = Snp("Nro_Renglon")
            Matriz(1, i) = Snp("Observaciones")
            Matriz(2, i) = Snp("IdUnidad")
            Matriz(3, i) = Snp("Cantidad")
            Matriz(4, i) = Format(Snp("Precio_Unitario"), "Fixed")
            Matriz(5, i) = Format(Snp("Precio_Total"), "Fixed")
            Matriz(6, i) = Format(Snp("Porc_IVA"), "Fixed")
            Matriz(7, i) = Format(Snp("Imp_IVA"), "Fixed")
            Matriz(8, i) = Format(Snp("PrecioUnitario_Net"), "Fixed")
            Matriz(9, i) = Snp("Fecha_Recepcion")
            If i < mFils - 1 Then Snp.MoveNext
        Next i
    End If
    DBGrid1.Enabled = True
    DBGrid1.Refresh
    Screen.MousePointer = 0
End Sub

Private Sub TraerOC()
    Traigo Me, "Proveedores", "Codigo", tbOC("IdProveedor"), "Razon-Social", Combo1
    If Combo1.Tag <> "" Then
        sqlPRV = "SELECT PROVEEDORES.CODIGO, PROVEEDORES.DIRECCION, PROVEEDORES.CUIT, IVA.DESCRIPCION, CIUDADES.DESCRIPCION "
        sqlPRV = sqlPRV & "FROM (PROVEEDORES LEFT JOIN IVA ON PROVEEDORES.IVA = IVA.CODIGO) LEFT JOIN CIUDADES ON PROVEEDORES.LOCALIDAD = CIUDADES.CODIGO "
        sqlPRV = sqlPRV & "WHERE PROVEEDORES.CODIGO = " & Combo1.Tag
        Set tp = DB.OpenRecordset(sqlPRV)
        If tp.RecordCount > 0 Then
            tp.MoveFirst
            Text1 = tp("Cuit")
            Text22 = tp("Direccion")
            Text23 = tp("Iva.Descripcion")
            Text24 = tp("Ciudades.Descripcion")
        End If
    End If
    
    Select Case tbOC("IdStatus")
        Case 1
            lblStatus = "OC EMITIDA"
        Case 2
            lblStatus = "OC ENTREGADA"
        Case 3
            lblStatus = "OC RECHAZADA"
        Case 4
            lblStatus = "OC FACTURADA PARCIALMENTE"
        Case 5
            lblStatus = "OC FACTURADA"
        Case 0
            lblStatus = "OC ANULADA"
    End Select
    If IsDate(tbOC("Fecha")) Then DateE.Text = tbOC("Fecha")
    Traigo Me, "Formas de Pago", "Codigo", tbOC("IdCondCpra"), "Descripcion", Combo2
    If IsDate(tbOC("Fecha_Vigencia")) Then DateV.Text = tbOC("Fecha_Vigencia")
    If IsDate(tbOC("Fecha_Aprobacion")) Then DateA.Text = tbOC("Fecha_Aprobacion")
    If IsDate(tbOC("Fecha_Recepcion")) Then DateR.Text = tbOC("Fecha_Recepcion")
    If IsDate(tbOC("Fecha_Cierre")) Then DateC.Text = tbOC("Fecha_Cierre")
    If tbOC("Comentarios") <> "" Then Text11 = tbOC("Comentarios")
    If tbOC("FormaPago") <> "" Then Text10 = tbOC("FormaPago")
    If tbOC("Importe_Total_OC") <> "" Then Text19 = tbOC("Importe_Total_OC")
    If tbOC("Importe_Total_IVA") <> "" Then Text20 = tbOC("Importe_Total_IVA")
    'If tbOC("Porc_Bonif") <> "" Then
    'If tbOC("Imp_Bonif") <> "" Then
    If tbOC("Total_Neto") <> "" Then Text21 = tbOC("Total_Neto")
    If tbOC("Comentarios") <> "" Then Text11 = tbOC("Comentarios")
    If tbOC("Confecciono") <> "" Then Text25 = tbOC("Confecciono")
    If tbOC("Retiro") <> "" Then Text26 = tbOC("Retiro")
    If tbOC("Autorizo") <> "" Then Text27 = tbOC("Autorizo")
    TraerItems
End Sub
Private Sub TraerProxOC()
    xQRY = "Proxima_OC"
    Set qdf = DB.QueryDefs(xQRY)
    Set rst = qdf.OpenRecordset
    If rst.RecordCount > 0 Then
        rst.MoveFirst
        Text9 = rst("ProxOC")
    Else
        Text9 = 1
    End If
End Sub

Private Sub Validar()
    Valido Me, "Proveedores", "Razon-Social", Combo1.Text, "Codigo", Combo1
    If EncontroVal = 1 Then
        Combo1.Text = ""
        Combo1.Tag = ""
        Combo1.Clear
        Combo1.SetFocus
        Exit Sub
    End If

    If Not IsDate(DateE) Then
        EncontroVal = 1
        DateE.SetFocus
        Exit Sub
    End If
    If Not IsDate(DateR) Then
        EncontroVal = 1
        DateR.SetFocus
        Exit Sub
    End If
    If Not IsDate(DateA) Then
        EncontroVal = 1
        DateA.SetFocus
        Exit Sub
    End If
    If Not IsDate(DateV) Then
        EncontroVal = 1
        DateV.SetFocus
        Exit Sub
    End If
    If Not IsDate(DateC) Then
        EncontroVal = 1
        DateC.SetFocus
        Exit Sub
    End If

    Valido Me, "Formas de Pago", "Descripcion", Combo2.Text, "Codigo", Combo2
    If EncontroVal = 1 Then
        Combo2.Text = "": Combo2.Tag = ""
        Combo2.SetFocus
        Exit Sub
    End If

End Sub
Private Sub ValidarItem()
    If IsDate(DateRec) Then
        fr = DateRec
    Else
        fr = ""
    End If
    If Text12 = "" Then
        EncontroVal = 1
        Text12.SetFocus
        Exit Sub
    End If
    Valido Me, "Unidades", "IdUnidad", Combo3.Text, "IdUnidad", Combo3
    If EncontroVal = 1 Then
        Combo3.Text = ""
        Combo3.Tag = ""
        Combo3.SetFocus
        Exit Sub
    End If
End Sub

Private Sub cmdCancel_Click()
    Limpiar
    Text9.SetFocus
End Sub

Private Sub cmdCons_Click()
    BusqOC.Show 1
End Sub

Private Sub cmdElim_Click()
    If InStr(Permiso, "B") = 0 Then
        MsgBox "No tiene autorización para dar de Baja", vbCritical
        Exit Sub
    End If
        
    R = MsgBox("¿Confirma la eliminación de la OC Nº " & Format(Text9, "00000000") & "?", 36)
    If R = 6 Then
        DB.Execute "Delete * from OC where IdOC = " & Text9.Tag
        DB.Execute "Delete * from OC_ITEMS where IdOC = " & Text9.Tag
    End If
    cmdCancel_Click
End Sub

Private Sub cmdGuard_Click()
    EncontroVal = 0
    Validar
    If EncontroVal = 0 Then Guardar
End Sub

Private Sub cmdImp_Click()
    If InStr(Permiso, "I") = 0 Then
        MsgBox "No tiene autorización para Imprimir", vbCritical
        Exit Sub
    End If
    
    IM.Execute "Delete * from IMPRESION"
    Set tbImp = IM.OpenRecordset("IMPRESION")
    If tbImp.RecordCount > 0 Then
        tbImp.MoveFirst
        Do Until tbImp.EOF
            tbImp.Delete
            tbImp.MoveNext
        Loop
    End If
    
    Set Snp = Nothing
    xCons = "Detalle_OC"
    Set Qry = DB.QueryDefs(xCons)
    Qry!OC = Text9.Tag
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveFirst
        Do Until Snp.EOF
        
'            EnLetras = sw.ConvertCurrencyToSpanish(Val(Text21), "")
            tbImp.AddNew
            If Text9 <> "" Then tbImp("0") = Format(Text9, "00000000")
            tbImp("1") = Combo1.Text
            If Text22 <> "" Then tbImp("2") = Text22
            If Text24 <> "" Then tbImp("3") = Text24
            If Text23 <> "" Then tbImp("4") = Text23
            If Text1 <> "" Then tbImp("5") = Text1
            If Text10 <> "" Then tbImp("6") = Text10
            If Text11 <> "" Then tbImp("7") = Text11
        
            tbImp("8") = Snp("Nro_Renglon")
            tbImp("9") = Snp("Cantidad")
            tbImp("10") = Snp("IdUnidad")
            tbImp("11") = Snp("Observaciones")
            tbImp("12") = Snp("Precio_Unitario")
            tbImp("13") = Snp("PrecioUnitario_Net")
            tbImp("14") = Snp("Porc_IVA")
            tbImp("15") = Text19
            tbImp("16") = Text20
            tbImp("17") = Text21
            tbImp("18") = DateE
            tbImp("19") = DateR
            tbImp("20") = EnLetras
            
            If Text25 <> "" Then tbImp("21") = Text25
            If Text26 <> "" Then tbImp("22") = Text26
            If Text27 <> "" Then tbImp("23") = Text27

            tbImp.Update
            
            Snp.MoveNext
        Loop
    End If
   
    Listado "OC", CrystalReport1
End Sub

Private Sub cmdNO_Click()
    LimpiarItem
    Command1.SetFocus
End Sub

Private Sub cmdSI_Click()
    EncontroVal = 0
    ValidarItem
    If EncontroVal = 0 Then
        If Op = "A" Then
            AgregarItem
        Else
            Fi = Val(Text18) - 1
            EditarItem Fi
        End If
        LimpiarItem
        Command1.SetFocus
    End If
End Sub

Private Sub Combo1_GotFocus()
    Foco Combo1
    If Combo1 = "" Then
        Combo1 = "?"
        Combo1.SelStart = 1
    End If
End Sub


Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo1 <> "" Then
            BCombo Me, Combo1, "Proveedores", "Razon-Social", "Codigo", 2, "", tbProv
        End If
        If Combo1.Tag <> "" Then
            sqlPRV = "SELECT PROVEEDORES.CODIGO, PROVEEDORES.DIRECCION, PROVEEDORES.CUIT, IVA.DESCRIPCION, CIUDADES.DESCRIPCION "
            sqlPRV = sqlPRV & "FROM (PROVEEDORES LEFT JOIN IVA ON PROVEEDORES.IVA = IVA.CODIGO) LEFT JOIN CIUDADES ON PROVEEDORES.LOCALIDAD = CIUDADES.CODIGO "
            sqlPRV = sqlPRV & "WHERE PROVEEDORES.CODIGO = " & Combo1.Tag
            Set tp = DB.OpenRecordset(sqlPRV)
            If tp.RecordCount > 0 Then
                tp.MoveFirst
                Text1 = tp("Cuit")
                Text22 = tp("Direccion")
                Text23 = tp("Iva.Descripcion")
                Text24 = tp("Ciudades.Descripcion")
            End If
            DateE.SetFocus
        End If
    End If
End Sub


Private Sub Combo2_GotFocus()
    Foco Combo2
End Sub


Private Sub Combo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        'xSQL = "Select [DESCRIPCION], CODIGO from [FORMAS DE PAGO] where [DESCRIPCION] = '" & Combo2.Text & "'"
        'Set rst = DB.OpenRecordset(xSQL)
        'If rst.RecordCount > 0 Then
        '    rst.MoveFirst
        '    Combo2.Tag = rst("CODIGO")
        '    Text10 = Combo2.Text
        'End If
        'Set rst = Nothing
        
        If Combo2 <> "" Then
            BCombo Me, Combo2, "Formas de Pago", "Descripcion", "Codigo", 2, "", tbFPago
        End If
        
        If Combo2.Tag <> "" Then
            Text10 = Combo2.Text
            Text10.SetFocus
        End If
    End If
End Sub


Private Sub Combo3_GotFocus()
    Foco Combo3
End Sub


Private Sub Combo3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3 <> "" Then
            BCombo Me, Combo3, "Unidades", "IdUnidad", "IdUnidad", 2, "", tbUnid
            If Combo3.Tag <> "" Then Text2.SetFocus
        End If
    End If
End Sub


Private Sub Command1_Click()
    LimpiarItem
    Op = "A"
    cmdSI.Enabled = True
    cmdNO.Enabled = True
    Text12.SetFocus
End Sub

Private Sub Command2_Click()
    Op = "B"
    Text18 = ""
    Frame2.Visible = True
    Text18.SetFocus
End Sub

Private Sub Command3_Click()
    Op = "M"
    Text18 = ""
    Frame2.Visible = True
    Text18.SetFocus
End Sub


Private Sub DateA_GotFocus()
    With DateA
        .SelStart = 0
        .SelLength = 10
    End With
End Sub


Private Sub DateA_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateA) Then
            DateV.SetFocus
        Else
            DateA.Mask = "": DateA.Text = "": DateA.Mask = "##/##/####"
        End If
    End If
End Sub


Private Sub DateC_GotFocus()
    With DateC
        .SelStart = 0
        .SelLength = 10
    End With
End Sub


Private Sub DateC_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateC) Then
            Combo2.SetFocus
        Else
            DateC.Mask = "": DateC.Text = "": DateC.Mask = "##/##/####"
        End If
    End If
End Sub


Private Sub DateE_GotFocus()
    With DateE
        .SelStart = 0
        .SelLength = 10
    End With
End Sub


Private Sub DateE_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateE) Then
            DateR.SetFocus
        Else
            DateE.Mask = "": DateE.Text = "": DateE.Mask = "##/##/####"
        End If
    End If
End Sub


Private Sub DateR_GotFocus()
    With DateR
        .SelStart = 0
        .SelLength = 10
    End With
End Sub


Private Sub DateR_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateR) Then
            DateA.SetFocus
        Else
            DateR.Mask = "": DateR.Text = "": DateR.Mask = "##/##/####"
        End If
    End If
End Sub


Private Sub DateRec_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateRec) Then
            Combo3.SetFocus
        Else
            DateRec.Mask = "": DateRec.Text = "": DateRec.Mask = "##/##/####"
        End If
    End If
End Sub


Private Sub DateV_GotFocus()
    With DateV
        .SelStart = 0
        .SelLength = 10
    End With
End Sub


Private Sub DateV_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateV) Then
            DateC.SetFocus
        Else
            DateV.Mask = "": DateV.Text = "": DateV.Mask = "##/##/####"
        End If
    End If
End Sub




Private Sub DBGrid1_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    LeoDatosM ByVal RowBuf, StartLocation, ByVal ReadPriorRows, Matriz, ByVal mFils
End Sub


Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Consultar", vbCritical
        Unload Me
    Else
        Text9.SetFocus
    End If
End Sub

Private Sub Form_Initialize()
    Set sw = New cls_NumSpanishWord
End Sub


Private Sub Form_Load()
    Set tbProv = DB.OpenRecordset("Proveedores")
    Set tbFPago = DB.OpenRecordset("Formas de Pago")
    Set tbUnid = DB.OpenRecordset("Unidades")
    Set tbOC = DB.OpenRecordset("OC")
    Set tbOCI = DB.OpenRecordset("OC_ITEMS")
    
    Lleno tbFPago, Combo2, "Descripcion"
    Lleno tbUnid, Combo3, "IdUnidad"
    Limpiar
    Permiso = qPermisos(ByVal gbNivel, "OC01")
End Sub

Private Sub Limpiar()
    cmdGuard.Enabled = False
    cmdImp.Enabled = False
    cmdElim.Enabled = False
    Frame2.Visible = False
    Erase Matriz
    mFils = -1
    mCols = 10
    DBGrid1.Refresh
        
    Combo1.Text = "": Combo1.Tag = "": Combo1.Clear
    Text1 = ""
    Text2 = ""
    Text3 = "3": Text4 = "FABRICA DE COLUMNAS": Text5 = 1
    Text6 = "OC": Text7 = "2000": Text8 = "O"
    Text9.Tag = ""
    Text22 = "": Text23 = "": Text24 = ""
    Text25 = "": Text26 = "": Text27 = ""
    Check1.Value = 1
    TraerProxOC
    lblNew.Visible = False
    lblStatus.Caption = ""
    DateE = Date
    DateA = Date
    DateR = Date
    DateV = Date
    DateC = Date
    Combo2.Text = "": Combo2.Tag = ""
    Text10 = ""
    Text11 = ""
    Text19 = ""
    Text20 = ""
    Text21 = ""
    SSTab1.Tab = 0
    LimpiarItem
End Sub


Private Sub Form_Terminate()
    Set sw = Nothing
End Sub

Private Sub SSTab1_Click(PreviousTab As Integer)
    If SSTab1.Tab = 2 Then Text11.SetFocus
End Sub

Private Sub Text10_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        SSTab1.Tab = 1
        Command1.SetFocus
    End If
End Sub




Private Sub Text12_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text12 <> "" Then
            DateRec.SetFocus
        End If
    End If
End Sub


Private Sub Text13_Change()
    ActualizarTotales
End Sub

Private Sub Text13_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text13) Then
            Text13 = Format(Text13, "Fixed")
            Text15.SetFocus
        Else
            Text13 = ""
        End If
    End If
End Sub


Private Sub Text15_Change()
    ActualizarTotales
End Sub

Private Sub Text15_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text15) Then
            Text15 = Format(Text15, "Fixed")
            cmdSI.SetFocus
        Else
            Text15 = ""
        End If
    End If
End Sub


Private Sub Text18_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text18 = "" Then Exit Sub
        If Not IsNumeric(Text18) Then
            Text18 = ""
            Exit Sub
        End If
        If Val(Text18) = 0 Or Val(Text18) > mFils Then
            Text18 = ""
            Exit Sub
        End If
        
        Fila = Val(Text18) - 1
        BajarItem (Fila)
        
        If Op = "B" Then
            R = MsgBox("¿Confirma la eliminación de " & Matriz(1, Fila) & "?", 36)
            If R = 6 Then
                Text19 = Format(Val(Text19) - Val(Matriz(5, Fila)), "Fixed")
                Text20 = Format(Val(Text20) - Val(Matriz(7, Fila)), "Fixed")
                Text21 = Format(Val(Text21) - Val(Matriz(8, Fila)), "Fixed")
    
                BorroFilaM DBGrid1, ByVal Fila, Matriz, mFils, mCols
                DBGrid1.Refresh
                Renumerar
            End If
            Text18 = ""
            Frame2.Visible = False
            LimpiarItem
            If Command1.Enabled = True Then Command1.SetFocus
        Else
            Text19 = Format(Val(Text19) - Val(Matriz(5, Fila)), "Fixed")
            Text20 = Format(Val(Text20) - Val(Matriz(7, Fila)), "Fixed")
            Text21 = Format(Val(Text21) - Val(Matriz(8, Fila)), "Fixed")
            
            cmdSI.Enabled = True
            cmdNO.Enabled = True
            Text12.SetFocus
        End If
        
    End If
End Sub

Private Sub Text2_Change()
    ActualizarTotales
End Sub


Private Sub Text2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text2) Then
            Text13.SetFocus
        Else
            Text2 = ""
        End If
    End If
End Sub


Private Sub Text25_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text26.SetFocus
    End If
End Sub


Private Sub Text26_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text27.SetFocus
    End If
End Sub


Private Sub Text27_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If cmdGuard.Enabled = True Then cmdGuard.SetFocus
    End If
End Sub


Private Sub Text7_GotFocus()
    With Text7
        .SelStart = 0
        .SelLength = Len(Text7)
    End With
End Sub

Private Sub Text7_KeyPress(KeyAscii As Integer)
    If KeyAscii = 3 Then
        If IsNumeric(Text7) Then
            Text9.SetFocus
        Else
            Text7 = "2000"
        End If
    End If
End Sub


Private Sub Text9_GotFocus()
    With Text9
        .SelStart = 0
        .SelLength = Len(Text9)
    End With
End Sub

Private Sub Text9_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        'Me fijo si existe
        tbOC.Index = "Clave"
        tbOC.Seek "=", Text3, Text5, Text6, Text7, Text8, Text9
        If tbOC.NoMatch Then
            lblNew.Visible = True
            cmdImp.Enabled = False
            cmdElim.Enabled = False
            cmdGuard.Enabled = True
            Combo1.SetFocus
        Else
            cmdImp.Enabled = True
            cmdElim.Enabled = True
            cmdGuard.Enabled = True
            Text9.Tag = tbOC("IdOC")
            TraerOC
        End If
    End If
End Sub

