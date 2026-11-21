VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "comctl32.ocx"
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form frmDobleT10 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cómputo de Columnas Doble T-10"
   ClientHeight    =   8370
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11040
   Icon            =   "frmDobleT10.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8370
   ScaleWidth      =   11040
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   4800
      Top             =   3840
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
      WindowShowRefreshBtn=   -1  'True
   End
   Begin VB.OptionButton Option1 
      Caption         =   "Imprimir &base"
      Height          =   255
      Index           =   0
      Left            =   5760
      TabIndex        =   170
      Top             =   120
      Width           =   1335
   End
   Begin VB.OptionButton Option1 
      Caption         =   "Imprimir &variable"
      Height          =   255
      Index           =   1
      Left            =   5760
      TabIndex        =   169
      Top             =   360
      Width           =   1575
   End
   Begin VB.CommandButton cmdGuard 
      Height          =   495
      Left            =   7440
      MaskColor       =   &H00FFFFFF&
      Picture         =   "frmDobleT10.frx":058A
      Style           =   1  'Graphical
      TabIndex        =   98
      ToolTipText     =   "Guardar los cambios"
      Top             =   120
      Width           =   615
   End
   Begin VB.ComboBox Combo1 
      Height          =   315
      Left            =   1200
      Sorted          =   -1  'True
      TabIndex        =   0
      Text            =   "Combo1"
      Top             =   240
      Width           =   4215
   End
   Begin ComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   255
      Left            =   0
      TabIndex        =   120
      Top             =   8115
      Width           =   11040
      _ExtentX        =   19473
      _ExtentY        =   450
      Style           =   1
      SimpleText      =   ""
      _Version        =   327682
      BeginProperty Panels {0713E89E-850A-101B-AFC0-4210102A8DA7} 
         NumPanels       =   1
         BeginProperty Panel1 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
         EndProperty
      EndProperty
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   7335
      Left            =   120
      TabIndex        =   103
      Top             =   720
      Width           =   10815
      _ExtentX        =   19076
      _ExtentY        =   12938
      _Version        =   393216
      TabOrientation  =   1
      Style           =   1
      Tabs            =   2
      TabHeight       =   520
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Cómputo variable"
      TabPicture(0)   =   "frmDobleT10.frx":0F8C
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label32"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label33"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label34"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label35"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Label36"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Label37"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Label38"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Label39"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Label40"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "Label41"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "Label42"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "Label44"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "Label45"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "Label46"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "Label47"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "Label48"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "Label49"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "Label50"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "Label51"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "Label52"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "Label53"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "Label54"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "Label55"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "Label56"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).Control(24)=   "Label57"
      Tab(0).Control(24).Enabled=   0   'False
      Tab(0).Control(25)=   "Label58"
      Tab(0).Control(25).Enabled=   0   'False
      Tab(0).Control(26)=   "Label59"
      Tab(0).Control(26).Enabled=   0   'False
      Tab(0).Control(27)=   "Label60"
      Tab(0).Control(27).Enabled=   0   'False
      Tab(0).Control(28)=   "Label61"
      Tab(0).Control(28).Enabled=   0   'False
      Tab(0).Control(29)=   "Label62"
      Tab(0).Control(29).Enabled=   0   'False
      Tab(0).Control(30)=   "Label63"
      Tab(0).Control(30).Enabled=   0   'False
      Tab(0).Control(31)=   "DBGridV"
      Tab(0).Control(31).Enabled=   0   'False
      Tab(0).Control(32)=   "Combo2v"
      Tab(0).Control(32).Enabled=   0   'False
      Tab(0).Control(33)=   "Text1v"
      Tab(0).Control(33).Enabled=   0   'False
      Tab(0).Control(34)=   "Combo3v"
      Tab(0).Control(34).Enabled=   0   'False
      Tab(0).Control(35)=   "Text2v"
      Tab(0).Control(35).Enabled=   0   'False
      Tab(0).Control(36)=   "Combo4v"
      Tab(0).Control(36).Enabled=   0   'False
      Tab(0).Control(37)=   "Text3v"
      Tab(0).Control(37).Enabled=   0   'False
      Tab(0).Control(38)=   "Combo5v"
      Tab(0).Control(38).Enabled=   0   'False
      Tab(0).Control(39)=   "Text4v"
      Tab(0).Control(39).Enabled=   0   'False
      Tab(0).Control(40)=   "Combo6v"
      Tab(0).Control(40).Enabled=   0   'False
      Tab(0).Control(41)=   "Text5v"
      Tab(0).Control(41).Enabled=   0   'False
      Tab(0).Control(42)=   "Text6v"
      Tab(0).Control(42).Enabled=   0   'False
      Tab(0).Control(43)=   "Text7v"
      Tab(0).Control(43).Enabled=   0   'False
      Tab(0).Control(44)=   "Text11v"
      Tab(0).Control(44).Enabled=   0   'False
      Tab(0).Control(45)=   "Text10v"
      Tab(0).Control(45).Enabled=   0   'False
      Tab(0).Control(46)=   "Combo7v"
      Tab(0).Control(46).Enabled=   0   'False
      Tab(0).Control(47)=   "Text9v"
      Tab(0).Control(47).Enabled=   0   'False
      Tab(0).Control(48)=   "Text8v"
      Tab(0).Control(48).Enabled=   0   'False
      Tab(0).Control(49)=   "Frame2v"
      Tab(0).Control(49).Enabled=   0   'False
      Tab(0).Control(50)=   "cmdAddV"
      Tab(0).Control(50).Enabled=   0   'False
      Tab(0).Control(51)=   "Text31v"
      Tab(0).Control(51).Enabled=   0   'False
      Tab(0).Control(52)=   "Text29v"
      Tab(0).Control(52).Enabled=   0   'False
      Tab(0).Control(53)=   "Text27v"
      Tab(0).Control(53).Enabled=   0   'False
      Tab(0).Control(54)=   "Text25v"
      Tab(0).Control(54).Enabled=   0   'False
      Tab(0).Control(55)=   "Text22v"
      Tab(0).Control(55).Enabled=   0   'False
      Tab(0).Control(56)=   "Text19v"
      Tab(0).Control(56).Enabled=   0   'False
      Tab(0).Control(57)=   "Text15v"
      Tab(0).Control(57).Enabled=   0   'False
      Tab(0).Control(58)=   "Text32v"
      Tab(0).Control(58).Enabled=   0   'False
      Tab(0).Control(59)=   "Text24v"
      Tab(0).Control(59).Enabled=   0   'False
      Tab(0).Control(60)=   "Text23v"
      Tab(0).Control(60).Enabled=   0   'False
      Tab(0).Control(61)=   "Text20v"
      Tab(0).Control(61).Enabled=   0   'False
      Tab(0).Control(62)=   "Text21v"
      Tab(0).Control(62).Enabled=   0   'False
      Tab(0).Control(63)=   "Text26v"
      Tab(0).Control(63).Enabled=   0   'False
      Tab(0).Control(64)=   "Text28v"
      Tab(0).Control(64).Enabled=   0   'False
      Tab(0).Control(65)=   "Text30v"
      Tab(0).Control(65).Enabled=   0   'False
      Tab(0).Control(66)=   "Text17v"
      Tab(0).Control(66).Enabled=   0   'False
      Tab(0).Control(67)=   "Text16v"
      Tab(0).Control(67).Enabled=   0   'False
      Tab(0).Control(68)=   "cmdSIv"
      Tab(0).Control(68).Enabled=   0   'False
      Tab(0).Control(69)=   "Text14v"
      Tab(0).Control(69).Enabled=   0   'False
      Tab(0).Control(70)=   "Text13v"
      Tab(0).Control(70).Enabled=   0   'False
      Tab(0).Control(71)=   "Combo9v"
      Tab(0).Control(71).Enabled=   0   'False
      Tab(0).Control(72)=   "Text12v"
      Tab(0).Control(72).Enabled=   0   'False
      Tab(0).Control(73)=   "Combo8v"
      Tab(0).Control(73).Enabled=   0   'False
      Tab(0).Control(74)=   "cmdEditV"
      Tab(0).Control(74).Enabled=   0   'False
      Tab(0).Control(75)=   "cmdDelV"
      Tab(0).Control(75).Enabled=   0   'False
      Tab(0).Control(76)=   "cmdNOv"
      Tab(0).Control(76).Enabled=   0   'False
      Tab(0).Control(77)=   "txtCP"
      Tab(0).Control(77).Enabled=   0   'False
      Tab(0).Control(78)=   "cmdRecalc"
      Tab(0).Control(78).Enabled=   0   'False
      Tab(0).Control(79)=   "cmdMOv"
      Tab(0).Control(79).Enabled=   0   'False
      Tab(0).Control(80)=   "cmdBase"
      Tab(0).Control(80).Enabled=   0   'False
      Tab(0).ControlCount=   81
      TabCaption(1)   =   "Cómputo base"
      TabPicture(1)   =   "frmDobleT10.frx":0FA8
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Label7"
      Tab(1).Control(1)=   "Label6"
      Tab(1).Control(2)=   "Label5"
      Tab(1).Control(3)=   "Label4"
      Tab(1).Control(4)=   "Label3"
      Tab(1).Control(5)=   "Label2"
      Tab(1).Control(6)=   "Label14"
      Tab(1).Control(7)=   "Label8"
      Tab(1).Control(8)=   "Label9"
      Tab(1).Control(9)=   "Label10"
      Tab(1).Control(10)=   "Label11"
      Tab(1).Control(11)=   "Label12"
      Tab(1).Control(12)=   "Label13"
      Tab(1).Control(13)=   "Label15"
      Tab(1).Control(14)=   "Label16"
      Tab(1).Control(15)=   "Label17"
      Tab(1).Control(16)=   "Label19"
      Tab(1).Control(17)=   "Label20"
      Tab(1).Control(18)=   "Label21"
      Tab(1).Control(19)=   "Label22"
      Tab(1).Control(20)=   "Label23"
      Tab(1).Control(21)=   "Label24"
      Tab(1).Control(22)=   "Label25"
      Tab(1).Control(23)=   "Label26"
      Tab(1).Control(24)=   "Label27"
      Tab(1).Control(25)=   "Label28"
      Tab(1).Control(26)=   "Label29"
      Tab(1).Control(27)=   "Label30"
      Tab(1).Control(28)=   "Label31"
      Tab(1).Control(29)=   "DBGrid1"
      Tab(1).Control(30)=   "Text7"
      Tab(1).Control(31)=   "Text6"
      Tab(1).Control(32)=   "Text5"
      Tab(1).Control(33)=   "Combo6"
      Tab(1).Control(34)=   "Text4"
      Tab(1).Control(35)=   "Combo5"
      Tab(1).Control(36)=   "Text3"
      Tab(1).Control(37)=   "Combo4"
      Tab(1).Control(38)=   "Text2"
      Tab(1).Control(39)=   "Combo3"
      Tab(1).Control(40)=   "Text1"
      Tab(1).Control(41)=   "Text8"
      Tab(1).Control(42)=   "Text9"
      Tab(1).Control(43)=   "Combo7"
      Tab(1).Control(44)=   "Text10"
      Tab(1).Control(45)=   "Text11"
      Tab(1).Control(46)=   "cmdAdd"
      Tab(1).Control(47)=   "cmdEdit"
      Tab(1).Control(48)=   "cmdDel"
      Tab(1).Control(49)=   "Combo8"
      Tab(1).Control(50)=   "Text12"
      Tab(1).Control(51)=   "Combo9"
      Tab(1).Control(52)=   "Text13"
      Tab(1).Control(53)=   "Text14"
      Tab(1).Control(54)=   "Text15"
      Tab(1).Control(55)=   "cmdSI"
      Tab(1).Control(56)=   "cmdNO"
      Tab(1).Control(57)=   "Frame2"
      Tab(1).Control(58)=   "Text16"
      Tab(1).Control(59)=   "Text17"
      Tab(1).Control(60)=   "Text19"
      Tab(1).Control(61)=   "Text20"
      Tab(1).Control(62)=   "Text22"
      Tab(1).Control(63)=   "Text23"
      Tab(1).Control(64)=   "Text24"
      Tab(1).Control(65)=   "Text25"
      Tab(1).Control(66)=   "Text21"
      Tab(1).Control(67)=   "Text27"
      Tab(1).Control(68)=   "Text26"
      Tab(1).Control(69)=   "Text29"
      Tab(1).Control(70)=   "Text31"
      Tab(1).Control(71)=   "Text28"
      Tab(1).Control(72)=   "Text30"
      Tab(1).Control(73)=   "Text32"
      Tab(1).Control(74)=   "Combo2"
      Tab(1).Control(75)=   "cmdMO"
      Tab(1).ControlCount=   76
      Begin VB.CommandButton cmdMO 
         Height          =   375
         Left            =   -65760
         Picture         =   "frmDobleT10.frx":0FC4
         Style           =   1  'Graphical
         TabIndex        =   72
         ToolTipText     =   "Agregar mano de obra"
         Top             =   1440
         Width           =   375
      End
      Begin VB.CommandButton cmdBase 
         Height          =   375
         Left            =   10320
         Picture         =   "frmDobleT10.frx":12CE
         Style           =   1  'Graphical
         TabIndex        =   21
         ToolTipText     =   "Tomar datos cómputo base"
         Top             =   1515
         Width           =   375
      End
      Begin VB.CommandButton cmdMOv 
         Height          =   375
         Left            =   9960
         Picture         =   "frmDobleT10.frx":1E90
         Style           =   1  'Graphical
         TabIndex        =   20
         ToolTipText     =   "Agregar mano de obra"
         Top             =   1515
         Width           =   375
      End
      Begin VB.CommandButton cmdRecalc 
         Height          =   375
         Left            =   9600
         Picture         =   "frmDobleT10.frx":219A
         Style           =   1  'Graphical
         TabIndex        =   19
         ToolTipText     =   "Recalcular insumos"
         Top             =   1515
         Width           =   375
      End
      Begin VB.TextBox txtCP 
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
         Height          =   285
         Left            =   9000
         TabIndex        =   18
         Text            =   "txtCP"
         Top             =   1560
         Width           =   495
      End
      Begin VB.ComboBox Combo2 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   315
         Left            =   -73440
         Sorted          =   -1  'True
         TabIndex        =   52
         Text            =   "Combo2"
         Top             =   360
         Width           =   1095
      End
      Begin VB.CommandButton cmdNOv 
         Height          =   375
         Left            =   7560
         Picture         =   "frmDobleT10.frx":24A4
         Style           =   1  'Graphical
         TabIndex        =   35
         ToolTipText     =   "Cancelar ítem"
         Top             =   6120
         Width           =   375
      End
      Begin VB.CommandButton cmdDelV 
         Height          =   375
         Left            =   9120
         Picture         =   "frmDobleT10.frx":4876
         Style           =   1  'Graphical
         TabIndex        =   24
         ToolTipText     =   "Borrar ítem"
         Top             =   2115
         Width           =   495
      End
      Begin VB.CommandButton cmdEditV 
         Height          =   375
         Left            =   8640
         Picture         =   "frmDobleT10.frx":4E00
         Style           =   1  'Graphical
         TabIndex        =   23
         ToolTipText     =   "Modificar ítem"
         Top             =   2115
         Width           =   495
      End
      Begin VB.ComboBox Combo8v 
         Height          =   315
         Left            =   960
         Sorted          =   -1  'True
         TabIndex        =   27
         Text            =   "Combo8"
         Top             =   6120
         Width           =   3375
      End
      Begin VB.TextBox Text12v 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   960
         TabIndex        =   30
         Text            =   "Text12"
         Top             =   6480
         Width           =   975
      End
      Begin VB.ComboBox Combo9v 
         Height          =   315
         Left            =   2640
         Sorted          =   -1  'True
         TabIndex        =   31
         Text            =   "Combo9"
         Top             =   6480
         Width           =   975
      End
      Begin VB.TextBox Text13v 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   4560
         TabIndex        =   32
         Text            =   "Text13"
         Top             =   6480
         Width           =   1215
      End
      Begin VB.TextBox Text14v 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   6720
         TabIndex        =   33
         Text            =   "Text14"
         Top             =   6480
         Width           =   1215
      End
      Begin VB.CommandButton cmdSIv 
         Height          =   375
         Left            =   7200
         Picture         =   "frmDobleT10.frx":538A
         Style           =   1  'Graphical
         TabIndex        =   34
         ToolTipText     =   "Aceptar ítem"
         Top             =   6120
         Width           =   375
      End
      Begin VB.TextBox Text16v 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   6480
         TabIndex        =   29
         Text            =   "Text16"
         Top             =   6120
         Width           =   615
      End
      Begin VB.TextBox Text17v 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   4920
         TabIndex        =   28
         Text            =   "Text17"
         Top             =   6120
         Width           =   855
      End
      Begin VB.TextBox Text30v 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   9720
         Locked          =   -1  'True
         TabIndex        =   47
         Text            =   "Text30"
         Top             =   5280
         Width           =   855
      End
      Begin VB.TextBox Text28v 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   9720
         Locked          =   -1  'True
         TabIndex        =   45
         Text            =   "Text28"
         Top             =   4920
         Width           =   855
      End
      Begin VB.TextBox Text26v 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   9720
         Locked          =   -1  'True
         TabIndex        =   42
         Text            =   "Text26"
         Top             =   3960
         Width           =   855
      End
      Begin VB.TextBox Text21v 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   9720
         Locked          =   -1  'True
         TabIndex        =   40
         Text            =   "Text21"
         Top             =   3600
         Width           =   855
      End
      Begin VB.TextBox Text20v 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   9720
         Locked          =   -1  'True
         TabIndex        =   38
         Text            =   "Text20"
         Top             =   3240
         Width           =   855
      End
      Begin VB.TextBox Text23v 
         Alignment       =   2  'Center
         ForeColor       =   &H00008000&
         Height          =   285
         Left            =   9240
         Locked          =   -1  'True
         TabIndex        =   48
         Text            =   "Text23"
         Top             =   5760
         Width           =   1335
      End
      Begin VB.TextBox Text24v 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   9240
         TabIndex        =   49
         Text            =   "Text24"
         Top             =   6120
         Width           =   1335
      End
      Begin VB.TextBox Text32v 
         Alignment       =   2  'Center
         ForeColor       =   &H000000C0&
         Height          =   285
         Left            =   9240
         Locked          =   -1  'True
         TabIndex        =   50
         Text            =   "Text32"
         Top             =   6480
         Width           =   1335
      End
      Begin VB.TextBox Text15v 
         Alignment       =   2  'Center
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   9240
         TabIndex        =   36
         Text            =   "Text15"
         Top             =   2760
         Width           =   1335
      End
      Begin VB.TextBox Text19v 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   9240
         TabIndex        =   37
         Text            =   "Text19"
         Top             =   3240
         Width           =   495
      End
      Begin VB.TextBox Text22v 
         Alignment       =   2  'Center
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   9240
         TabIndex        =   43
         Text            =   "Text22"
         Top             =   4440
         Width           =   1335
      End
      Begin VB.TextBox Text25v 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   9240
         TabIndex        =   39
         Text            =   "Text25"
         Top             =   3600
         Width           =   495
      End
      Begin VB.TextBox Text27v 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   9240
         TabIndex        =   41
         Text            =   "Text27"
         Top             =   3960
         Width           =   495
      End
      Begin VB.TextBox Text29v 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   9240
         TabIndex        =   44
         Text            =   "Text29"
         Top             =   4920
         Width           =   495
      End
      Begin VB.TextBox Text31v 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   9240
         TabIndex        =   46
         Text            =   "Text31"
         Top             =   5280
         Width           =   495
      End
      Begin VB.CommandButton cmdAddV 
         Height          =   375
         Left            =   8160
         Picture         =   "frmDobleT10.frx":775C
         Style           =   1  'Graphical
         TabIndex        =   22
         ToolTipText     =   "Agregar ítem"
         Top             =   2115
         Width           =   495
      End
      Begin VB.Frame Frame2v 
         BorderStyle     =   0  'None
         Height          =   615
         Left            =   9720
         TabIndex        =   147
         Top             =   1920
         Visible         =   0   'False
         Width           =   855
         Begin VB.TextBox Text18v 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   240
            TabIndex        =   25
            Text            =   "Text18"
            Top             =   240
            Width           =   495
         End
         Begin VB.Label Label43 
            AutoSize        =   -1  'True
            Caption         =   "#"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   90
            TabIndex        =   148
            Top             =   255
            Width           =   105
         End
      End
      Begin VB.TextBox Text8v 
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
         Height          =   285
         Left            =   5520
         Locked          =   -1  'True
         TabIndex        =   13
         Text            =   "Text8"
         Top             =   960
         Width           =   1095
      End
      Begin VB.TextBox Text9v 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   9000
         TabIndex        =   16
         Text            =   "Text9"
         Top             =   960
         Width           =   735
      End
      Begin VB.ComboBox Combo7v 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   6840
         Locked          =   -1  'True
         Sorted          =   -1  'True
         TabIndex        =   14
         Text            =   "Combo7"
         Top             =   960
         Width           =   1095
      End
      Begin VB.TextBox Text10v 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   9960
         TabIndex        =   17
         Text            =   "Text10"
         Top             =   960
         Width           =   615
      End
      Begin VB.TextBox Text11v 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   8160
         TabIndex        =   15
         Text            =   "Text11"
         Top             =   960
         Width           =   735
      End
      Begin VB.TextBox Text7v 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   4200
         TabIndex        =   12
         Text            =   "Text7"
         Top             =   960
         Width           =   1095
      End
      Begin VB.TextBox Text6v 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2880
         TabIndex        =   11
         Text            =   "Text6"
         Top             =   960
         Width           =   1095
      End
      Begin VB.TextBox Text5v 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   240
         Locked          =   -1  'True
         TabIndex        =   9
         Text            =   "Text5"
         Top             =   960
         Width           =   1095
      End
      Begin VB.ComboBox Combo6v 
         Height          =   315
         Left            =   1560
         Sorted          =   -1  'True
         TabIndex        =   10
         Text            =   "Combo6"
         Top             =   960
         Width           =   1095
      End
      Begin VB.TextBox Text4v 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   8160
         TabIndex        =   7
         Text            =   "Text4"
         Top             =   360
         Width           =   1095
      End
      Begin VB.ComboBox Combo5v 
         Height          =   315
         Left            =   9480
         Sorted          =   -1  'True
         TabIndex        =   8
         Text            =   "Combo5"
         Top             =   360
         Width           =   1095
      End
      Begin VB.TextBox Text3v 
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
         Height          =   285
         Left            =   5520
         TabIndex        =   5
         Text            =   "Text3"
         Top             =   360
         Width           =   1095
      End
      Begin VB.ComboBox Combo4v 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   6840
         Sorted          =   -1  'True
         TabIndex        =   6
         Text            =   "Combo4"
         Top             =   360
         Width           =   1095
      End
      Begin VB.TextBox Text2v 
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
         ForeColor       =   &H00400040&
         Height          =   285
         Left            =   2880
         TabIndex        =   3
         Text            =   "Text2"
         Top             =   360
         Width           =   1095
      End
      Begin VB.ComboBox Combo3v 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   315
         Left            =   4200
         Sorted          =   -1  'True
         TabIndex        =   4
         Text            =   "Combo3"
         Top             =   360
         Width           =   1095
      End
      Begin VB.TextBox Text1v 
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
         ForeColor       =   &H00400040&
         Height          =   285
         Left            =   240
         TabIndex        =   1
         Text            =   "Text1"
         Top             =   360
         Width           =   1095
      End
      Begin VB.ComboBox Combo2v 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   315
         Left            =   1560
         Sorted          =   -1  'True
         TabIndex        =   2
         Text            =   "Combo2"
         Top             =   360
         Width           =   1095
      End
      Begin VB.TextBox Text32 
         Alignment       =   2  'Center
         ForeColor       =   &H000000C0&
         Height          =   285
         Left            =   -65760
         Locked          =   -1  'True
         TabIndex        =   88
         Text            =   "Text32"
         Top             =   6120
         Width           =   1335
      End
      Begin VB.TextBox Text30 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   -65280
         Locked          =   -1  'True
         TabIndex        =   85
         Text            =   "Text30"
         Top             =   4680
         Width           =   855
      End
      Begin VB.TextBox Text28 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   -65280
         Locked          =   -1  'True
         TabIndex        =   83
         Text            =   "Text28"
         Top             =   4320
         Width           =   855
      End
      Begin VB.TextBox Text31 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   -65760
         TabIndex        =   84
         Text            =   "Text31"
         Top             =   4680
         Width           =   495
      End
      Begin VB.TextBox Text29 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   -65760
         TabIndex        =   82
         Text            =   "Text29"
         Top             =   4320
         Width           =   495
      End
      Begin VB.TextBox Text26 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   -65280
         Locked          =   -1  'True
         TabIndex        =   80
         Text            =   "Text26"
         Top             =   3360
         Width           =   855
      End
      Begin VB.TextBox Text27 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   -65760
         TabIndex        =   79
         Text            =   "Text27"
         Top             =   3360
         Width           =   495
      End
      Begin VB.TextBox Text21 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   -65280
         Locked          =   -1  'True
         TabIndex        =   78
         Text            =   "Text21"
         Top             =   3000
         Width           =   855
      End
      Begin VB.TextBox Text25 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   -65760
         TabIndex        =   77
         Text            =   "Text25"
         Top             =   3000
         Width           =   495
      End
      Begin VB.TextBox Text24 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   -65760
         TabIndex        =   87
         Text            =   "Text24"
         Top             =   5640
         Width           =   1335
      End
      Begin VB.TextBox Text23 
         Alignment       =   2  'Center
         ForeColor       =   &H00008000&
         Height          =   285
         Left            =   -65760
         Locked          =   -1  'True
         TabIndex        =   86
         Text            =   "Text23"
         Top             =   5280
         Width           =   1335
      End
      Begin VB.TextBox Text22 
         Alignment       =   2  'Center
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   -65760
         TabIndex        =   81
         Text            =   "Text22"
         Top             =   3840
         Width           =   1335
      End
      Begin VB.TextBox Text20 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   -65280
         Locked          =   -1  'True
         TabIndex        =   76
         Text            =   "Text20"
         Top             =   2640
         Width           =   855
      End
      Begin VB.TextBox Text19 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   -65760
         TabIndex        =   75
         Text            =   "Text19"
         Top             =   2640
         Width           =   495
      End
      Begin VB.TextBox Text17 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   -70080
         TabIndex        =   90
         Text            =   "Text17"
         Top             =   6000
         Width           =   855
      End
      Begin VB.TextBox Text16 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   -68520
         TabIndex        =   91
         Text            =   "Text16"
         Top             =   6000
         Width           =   615
      End
      Begin VB.Frame Frame2 
         BorderStyle     =   0  'None
         Height          =   615
         Left            =   -65280
         TabIndex        =   121
         Top             =   1245
         Visible         =   0   'False
         Width           =   855
         Begin VB.TextBox Text18 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   240
            TabIndex        =   73
            Text            =   "Text18"
            Top             =   240
            Width           =   495
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            Caption         =   "#"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   90
            TabIndex        =   122
            Top             =   255
            Width           =   105
         End
      End
      Begin VB.CommandButton cmdNO 
         Height          =   375
         Left            =   -67440
         Picture         =   "frmDobleT10.frx":7CE6
         Style           =   1  'Graphical
         TabIndex        =   97
         ToolTipText     =   "Cancelar ítem"
         Top             =   6000
         Width           =   375
      End
      Begin VB.CommandButton cmdSI 
         Height          =   375
         Left            =   -67800
         Picture         =   "frmDobleT10.frx":A0B8
         Style           =   1  'Graphical
         TabIndex        =   96
         ToolTipText     =   "Aceptar ítem"
         Top             =   6000
         Width           =   375
      End
      Begin VB.TextBox Text15 
         Alignment       =   2  'Center
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   -65760
         TabIndex        =   74
         Text            =   "Text15"
         Top             =   2160
         Width           =   1335
      End
      Begin VB.TextBox Text14 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   -68280
         TabIndex        =   95
         Text            =   "Text14"
         Top             =   6360
         Width           =   1215
      End
      Begin VB.TextBox Text13 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   -70440
         TabIndex        =   94
         Text            =   "Text13"
         Top             =   6360
         Width           =   1215
      End
      Begin VB.ComboBox Combo9 
         Height          =   315
         Left            =   -72360
         Sorted          =   -1  'True
         TabIndex        =   93
         Text            =   "Combo9"
         Top             =   6360
         Width           =   975
      End
      Begin VB.TextBox Text12 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   -74040
         TabIndex        =   92
         Text            =   "Text12"
         Top             =   6360
         Width           =   975
      End
      Begin VB.ComboBox Combo8 
         Height          =   315
         Left            =   -74040
         Sorted          =   -1  'True
         TabIndex        =   89
         Text            =   "Combo8"
         Top             =   6000
         Width           =   3375
      End
      Begin VB.CommandButton cmdDel 
         Height          =   375
         Left            =   -66120
         Picture         =   "frmDobleT10.frx":C48A
         Style           =   1  'Graphical
         TabIndex        =   71
         ToolTipText     =   "Borrar ítem"
         Top             =   1440
         Width           =   375
      End
      Begin VB.CommandButton cmdEdit 
         Height          =   375
         Left            =   -66480
         Picture         =   "frmDobleT10.frx":CA14
         Style           =   1  'Graphical
         TabIndex        =   70
         ToolTipText     =   "Modificar ítem"
         Top             =   1440
         Width           =   375
      End
      Begin VB.CommandButton cmdAdd 
         Height          =   375
         Left            =   -66840
         Picture         =   "frmDobleT10.frx":CF9E
         Style           =   1  'Graphical
         TabIndex        =   69
         ToolTipText     =   "Agregar ítem"
         Top             =   1440
         Width           =   375
      End
      Begin VB.TextBox Text11 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   -66840
         TabIndex        =   65
         Text            =   "Text11"
         Top             =   960
         Width           =   735
      End
      Begin VB.TextBox Text10 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   -65040
         TabIndex        =   67
         Text            =   "Text10"
         Top             =   960
         Width           =   615
      End
      Begin VB.ComboBox Combo7 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   -68160
         Locked          =   -1  'True
         Sorted          =   -1  'True
         TabIndex        =   64
         Text            =   "Combo7"
         Top             =   960
         Width           =   1095
      End
      Begin VB.TextBox Text9 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   -66000
         TabIndex        =   66
         Text            =   "Text9"
         Top             =   960
         Width           =   735
      End
      Begin VB.TextBox Text8 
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
         Height          =   285
         Left            =   -69480
         Locked          =   -1  'True
         TabIndex        =   63
         Text            =   "Text8"
         Top             =   960
         Width           =   1095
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
         ForeColor       =   &H00400040&
         Height          =   285
         Left            =   -74760
         TabIndex        =   51
         Text            =   "Text1"
         Top             =   360
         Width           =   1095
      End
      Begin VB.ComboBox Combo3 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   315
         Left            =   -70800
         Sorted          =   -1  'True
         TabIndex        =   54
         Text            =   "Combo3"
         Top             =   360
         Width           =   1095
      End
      Begin VB.TextBox Text2 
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
         ForeColor       =   &H00400040&
         Height          =   285
         Left            =   -72120
         TabIndex        =   53
         Text            =   "Text2"
         Top             =   360
         Width           =   1095
      End
      Begin VB.ComboBox Combo4 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   -68160
         Sorted          =   -1  'True
         TabIndex        =   56
         Text            =   "Combo4"
         Top             =   360
         Width           =   1095
      End
      Begin VB.TextBox Text3 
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
         Height          =   285
         Left            =   -69480
         TabIndex        =   55
         Text            =   "Text3"
         Top             =   360
         Width           =   1095
      End
      Begin VB.ComboBox Combo5 
         Height          =   315
         Left            =   -65520
         Sorted          =   -1  'True
         TabIndex        =   58
         Text            =   "Combo5"
         Top             =   360
         Width           =   1095
      End
      Begin VB.TextBox Text4 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   -66840
         TabIndex        =   57
         Text            =   "Text4"
         Top             =   360
         Width           =   1095
      End
      Begin VB.ComboBox Combo6 
         Height          =   315
         Left            =   -73440
         Sorted          =   -1  'True
         TabIndex        =   60
         Text            =   "Combo6"
         Top             =   960
         Width           =   1095
      End
      Begin VB.TextBox Text5 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   -74760
         Locked          =   -1  'True
         TabIndex        =   59
         Text            =   "Text5"
         Top             =   960
         Width           =   1095
      End
      Begin VB.TextBox Text6 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   -72120
         TabIndex        =   61
         Text            =   "Text6"
         Top             =   960
         Width           =   1095
      End
      Begin VB.TextBox Text7 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   -70800
         TabIndex        =   62
         Text            =   "Text7"
         Top             =   960
         Width           =   1095
      End
      Begin MSDBGrid.DBGrid DBGrid1 
         Height          =   4455
         Left            =   -74760
         OleObjectBlob   =   "frmDobleT10.frx":D528
         TabIndex        =   68
         Top             =   1440
         Width           =   7695
      End
      Begin MSDBGrid.DBGrid DBGridV 
         Height          =   4455
         Left            =   240
         OleObjectBlob   =   "frmDobleT10.frx":EA62
         TabIndex        =   26
         Top             =   1440
         Width           =   7695
      End
      Begin VB.Label Label63 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Producida"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   8160
         TabIndex        =   168
         Top             =   1680
         Width           =   720
      End
      Begin VB.Label Label62 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cantidad"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   8160
         TabIndex        =   167
         Top             =   1440
         Width           =   630
      End
      Begin VB.Label Label61 
         AutoSize        =   -1  'True
         Caption         =   "Insumo"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   240
         TabIndex        =   166
         Top             =   6120
         Width           =   510
      End
      Begin VB.Label Label60 
         AutoSize        =   -1  'True
         Caption         =   "Cantidad"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   240
         TabIndex        =   165
         Top             =   6480
         Width           =   630
      End
      Begin VB.Label Label59 
         AutoSize        =   -1  'True
         Caption         =   "Pcio. Unit."
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   3720
         TabIndex        =   164
         Top             =   6480
         Width           =   735
      End
      Begin VB.Label Label58 
         AutoSize        =   -1  'True
         Caption         =   "Pcio. Total"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   5880
         TabIndex        =   163
         Top             =   6480
         Width           =   765
      End
      Begin VB.Label Label57 
         AutoSize        =   -1  'True
         Caption         =   "Unidad"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   2040
         TabIndex        =   162
         Top             =   6480
         Width           =   510
      End
      Begin VB.Label Label56 
         AutoSize        =   -1  'True
         Caption         =   "Metros"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   5880
         TabIndex        =   161
         Top             =   6120
         Width           =   480
      End
      Begin VB.Label Label55 
         AutoSize        =   -1  'True
         Caption         =   "Cant."
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   4440
         TabIndex        =   160
         Top             =   6120
         Width           =   375
      End
      Begin VB.Label Label54 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total General"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   8160
         TabIndex        =   159
         Top             =   5760
         Width           =   960
      End
      Begin VB.Label Label53 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Flete"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   8160
         TabIndex        =   158
         Top             =   6120
         Width           =   345
      End
      Begin VB.Label Label52 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor final"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   8160
         TabIndex        =   157
         Top             =   6480
         Width           =   690
      End
      Begin VB.Label Label51 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Subtotal 1"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   8160
         TabIndex        =   156
         Top             =   2760
         Width           =   720
      End
      Begin VB.Label Label50 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Gtos. Grales."
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   8160
         TabIndex        =   155
         Top             =   3120
         Width           =   915
      End
      Begin VB.Label Label49 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Impuestos (%)"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   8160
         TabIndex        =   154
         Top             =   3600
         Width           =   975
      End
      Begin VB.Label Label48 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Amort.x Un.(%)"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   8160
         TabIndex        =   153
         Top             =   3960
         Width           =   1035
      End
      Begin VB.Label Label47 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Subtotal 2"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   8160
         TabIndex        =   152
         Top             =   4440
         Width           =   720
      End
      Begin VB.Label Label46 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Imprevistos"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   8160
         TabIndex        =   151
         Top             =   4920
         Width           =   795
      End
      Begin VB.Label Label45 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Beneficio"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   8160
         TabIndex        =   150
         Top             =   5280
         Width           =   660
      End
      Begin VB.Label Label44 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "x Unidad (%)"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   8160
         TabIndex        =   149
         Top             =   3315
         Width           =   885
      End
      Begin VB.Label Label42 
         AutoSize        =   -1  'True
         Caption         =   "Diámetro base"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   5520
         TabIndex        =   146
         Top             =   720
         Width           =   1020
      End
      Begin VB.Label Label41 
         AutoSize        =   -1  'True
         Caption         =   "Bloquetes"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   9840
         TabIndex        =   145
         Top             =   720
         Width           =   705
      End
      Begin VB.Label Label40 
         AutoSize        =   -1  'True
         Caption         =   "Kgs. Esp."
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   9000
         TabIndex        =   144
         Top             =   720
         Width           =   675
      End
      Begin VB.Label Label39 
         AutoSize        =   -1  'True
         Caption         =   "Fac.diám."
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   8160
         TabIndex        =   143
         Top             =   720
         Width           =   690
      End
      Begin VB.Label Label38 
         AutoSize        =   -1  'True
         Caption         =   "Factor peso"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   2880
         TabIndex        =   142
         Top             =   720
         Width           =   840
      End
      Begin VB.Label Label37 
         AutoSize        =   -1  'True
         Caption         =   "Trenzas 3 x 3"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   4200
         TabIndex        =   141
         Top             =   720
         Width           =   960
      End
      Begin VB.Label Label36 
         AutoSize        =   -1  'True
         Caption         =   "Peso total"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   240
         TabIndex        =   140
         Top             =   720
         Width           =   705
      End
      Begin VB.Label Label35 
         AutoSize        =   -1  'True
         Caption         =   "Vol. hormigón"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   8160
         TabIndex        =   139
         Top             =   120
         Width           =   960
      End
      Begin VB.Label Label34 
         AutoSize        =   -1  'True
         Caption         =   "Diámetro cima"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   5520
         TabIndex        =   138
         Top             =   120
         Width           =   1005
      End
      Begin VB.Label Label33 
         AutoSize        =   -1  'True
         Caption         =   "Rotura"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   2880
         TabIndex        =   137
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label32 
         AutoSize        =   -1  'True
         Caption         =   "Longitud"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   240
         TabIndex        =   136
         Top             =   120
         Width           =   615
      End
      Begin VB.Label Label31 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor final"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -66840
         TabIndex        =   135
         Top             =   6120
         Width           =   690
      End
      Begin VB.Label Label30 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Flete"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -66840
         TabIndex        =   134
         Top             =   5640
         Width           =   345
      End
      Begin VB.Label Label29 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total General"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -66840
         TabIndex        =   133
         Top             =   5280
         Width           =   960
      End
      Begin VB.Label Label28 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "x Unidad (%)"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -66840
         TabIndex        =   132
         Top             =   2715
         Width           =   885
      End
      Begin VB.Label Label27 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Beneficio"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -66840
         TabIndex        =   131
         Top             =   4680
         Width           =   660
      End
      Begin VB.Label Label26 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Imprevistos"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -66840
         TabIndex        =   130
         Top             =   4320
         Width           =   795
      End
      Begin VB.Label Label25 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Subtotal 2"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -66840
         TabIndex        =   129
         Top             =   3840
         Width           =   720
      End
      Begin VB.Label Label24 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Amort.x Un.(%)"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -66840
         TabIndex        =   128
         Top             =   3360
         Width           =   1035
      End
      Begin VB.Label Label23 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Impuestos (%)"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -66840
         TabIndex        =   127
         Top             =   3000
         Width           =   975
      End
      Begin VB.Label Label22 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Gtos. Grales."
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -66840
         TabIndex        =   126
         Top             =   2520
         Width           =   915
      End
      Begin VB.Label Label21 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Subtotal 1"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -66840
         TabIndex        =   125
         Top             =   2160
         Width           =   720
      End
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         Caption         =   "Cant."
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -70560
         TabIndex        =   124
         Top             =   6000
         Width           =   375
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         Caption         =   "Metros"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -69120
         TabIndex        =   123
         Top             =   6000
         Width           =   480
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         Caption         =   "Unidad"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -72960
         TabIndex        =   119
         Top             =   6360
         Width           =   510
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         Caption         =   "Pcio. Total"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -69120
         TabIndex        =   118
         Top             =   6360
         Width           =   765
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         Caption         =   "Pcio. Unit."
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -71280
         TabIndex        =   117
         Top             =   6360
         Width           =   735
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "Cantidad"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -74760
         TabIndex        =   116
         Top             =   6360
         Width           =   630
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "Insumo"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -74760
         TabIndex        =   115
         Top             =   6000
         Width           =   510
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Fac.diám."
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -66840
         TabIndex        =   114
         Top             =   720
         Width           =   690
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Kgs. Esp."
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -66000
         TabIndex        =   113
         Top             =   720
         Width           =   675
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Bloquetes"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -65160
         TabIndex        =   112
         Top             =   720
         Width           =   705
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Diámetro base"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -69480
         TabIndex        =   111
         Top             =   720
         Width           =   1020
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         Caption         =   "Longitud"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -74760
         TabIndex        =   110
         Top             =   120
         Width           =   615
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Rotura"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -72120
         TabIndex        =   109
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Diámetro cima"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -69480
         TabIndex        =   108
         Top             =   120
         Width           =   1005
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Vol. hormigón"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -66840
         TabIndex        =   107
         Top             =   120
         Width           =   960
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Peso"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -74760
         TabIndex        =   106
         Top             =   720
         Width           =   360
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Trenzas 3 x 3"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -70800
         TabIndex        =   105
         Top             =   720
         Width           =   960
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Factor peso"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -72120
         TabIndex        =   104
         Top             =   720
         Width           =   840
      End
   End
   Begin VB.CommandButton cmdCancel 
      Height          =   495
      Left            =   8160
      MaskColor       =   &H00FFFFFF&
      Picture         =   "frmDobleT10.frx":1013C
      Style           =   1  'Graphical
      TabIndex        =   99
      ToolTipText     =   "Cancelar las modificaciones"
      Top             =   120
      Width           =   615
   End
   Begin VB.CommandButton cmdElim 
      Height          =   495
      Left            =   8880
      Picture         =   "frmDobleT10.frx":10446
      Style           =   1  'Graphical
      TabIndex        =   100
      ToolTipText     =   "Borrar el cómputo del artículo"
      Top             =   120
      Width           =   615
   End
   Begin VB.CommandButton cmdImp 
      Height          =   495
      Left            =   9600
      Picture         =   "frmDobleT10.frx":109D0
      Style           =   1  'Graphical
      TabIndex        =   101
      ToolTipText     =   "Imprimir el cómputo"
      Top             =   120
      Width           =   615
   End
   Begin VB.Image Image1 
      Height          =   480
      Left            =   10320
      Picture         =   "frmDobleT10.frx":1129A
      Top             =   120
      Width           =   480
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Artículo"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   480
      TabIndex        =   102
      Top             =   240
      Width           =   555
   End
End
Attribute VB_Name = "frmDobleT10"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim tUni As Recordset
Dim tMat As Recordset
Dim DimArt As Recordset
Dim InsArt As Recordset
Dim InsArtV As Recordset
Dim TotArt As Recordset
Dim tArtic As Recordset
Dim tbImp As Recordset

Dim Permiso As String
Dim Op As String * 1
Dim OpV As String * 1
Dim esMO As Boolean
Dim esMOv As Boolean

Dim MatrizV()
Dim mFilsV As Long
Dim mColsV As Long
Private Sub AgregarItemV()
    If OpV = "A" Then
        If mFilsV = -1 Then mFilsV = 0
        mFilsV = mFilsV + 1
        ReDim Preserve MatrizV(mColsV, mFilsV)
        
        MatrizV(0, mFilsV - 1) = mFilsV
        MatrizV(1, mFilsV - 1) = Combo8v.Text
        MatrizV(2, mFilsV - 1) = Text12v
        MatrizV(3, mFilsV - 1) = Combo9v.Text
        MatrizV(4, mFilsV - 1) = Text13v
        MatrizV(5, mFilsV - 1) = Text14v
        MatrizV(6, mFilsV - 1) = Combo8v.Tag
        MatrizV(7, mFilsV - 1) = Text17v
        MatrizV(8, mFilsV - 1) = Text16v
        MatrizV(9, mFilsV - 1) = StatusBar1.SimpleText
        If esMOv Then
            MatrizV(10, mFilsV - 1) = "S"
        Else
            MatrizV(10, mFilsV - 1) = "N"
        End If
    Else
        FilaV = Val(Text18v) - 1
        
        MatrizV(0, FilaV) = FilaV + 1
        MatrizV(1, FilaV) = Combo8v.Text
        MatrizV(2, FilaV) = Text12v
        MatrizV(3, FilaV) = Combo9v.Text
        MatrizV(4, FilaV) = Text13v
        MatrizV(5, FilaV) = Text14v
        MatrizV(6, FilaV) = Combo8v.Tag
        MatrizV(7, FilaV) = Text17v
        MatrizV(8, FilaV) = Text16v
        MatrizV(9, FilaV) = StatusBar1.SimpleText
        If esMOv Then
            MatrizV(10, FilaV) = "S"
        Else
            MatrizV(10, FilaV) = "N"
        End If
    End If
    DBGridV.Refresh
    If Text15v <> "" Then
        Text15v = CDbl(Text15v) + CDbl(Text14v)
    Else
        Text15v = CDbl(Text14v)
    End If
End Sub

Private Sub BajarItemV(F)
    If MatrizV(1, F) <> "" Then Combo8v.Text = MatrizV(1, F)
    If MatrizV(2, F) <> "" Then Text12v = MatrizV(2, F)
    If MatrizV(3, F) <> "" Then Combo9v.Text = MatrizV(3, F)
    If MatrizV(4, F) <> "" Then Text13v = MatrizV(4, F)
    If MatrizV(5, F) <> "" Then Text14v = MatrizV(5, F)
    If MatrizV(6, F) <> "" Then Combo8v.Tag = MatrizV(6, F)
    If MatrizV(7, F) <> "" Then Text17v = MatrizV(7, F)
    If MatrizV(8, F) <> "" Then Text16v = MatrizV(8, F)
    If MatrizV(9, F) <> "" Then StatusBar1.SimpleText = MatrizV(9, F)
    If MatrizV(10, F) <> "" Then
        If MatrizV(10, F) = "S" Then
            esMOv = True
        Else
            esMOv = False
        End If
    End If
End Sub

Private Sub DesglosarFormula()
    FormOrig = StatusBar1.SimpleText
    FormDest = FormOrig

    If FormDest <> "" Then
        FormDest = Replace(FormDest, "CANTIDAD_PRODUCIDA", 1, 1, -1, vbTextCompare)
        FormDest = Replace(FormDest, "CANTIDAD", (Text17.Text), 1, -1, vbTextCompare)
        FormDest = Replace(FormDest, "DIAMETRO_BASE", (Text8.Text), 1, -1, vbTextCompare)
        FormDest = Replace(FormDest, "LONGITUD", (Text1.Text), 1, -1, vbTextCompare)
        FormDest = Replace(FormDest, "METROS", (Text16.Text), 1, -1, vbTextCompare)
        FormDest = Replace(FormDest, "TRENZAS", (Text7.Text), 1, -1, vbTextCompare)
        FormDest = Replace(FormDest, "VOLUMEN_HORMIGON", (Text4.Text), 1, -1, vbTextCompare)
        FormDest = Replace(FormDest, "KGS_ESPIRAL", Text9.Text, 1, -1, vbTextCompare)
        FormDest = Replace(FormDest, "BLOQUETES", Text10.Text, 1, -1, vbTextCompare)
    End If
    If FormDest <> "" Then
        FormDest = APunto(FormDest)
        Set R = DB.OpenRecordset("Select " & FormDest & " as Rdo from Materiales")
        If R.RecordCount > 0 Then
            R.MoveFirst
            Text12.Text = R("Rdo")
        End If
        Set R = Nothing
    End If
End Sub
Private Sub DesglosarFormulaV()
    FormOrig = StatusBar1.SimpleText
    FormDest = FormOrig
    
    If FormDest <> "" Then
        FormDest = Replace(FormDest, "CANTIDAD_PRODUCIDA", txtCP, 1, -1, vbTextCompare)
        FormDest = Replace(FormDest, "CANTIDAD", Text17v.Text, 1, -1, vbTextCompare)
        FormDest = Replace(FormDest, "DIAMETRO_BASE", Text8v.Text, 1, -1, vbTextCompare)
        FormDest = Replace(FormDest, "LONGITUD", Text1v.Text, 1, -1, vbTextCompare)
        FormDest = Replace(FormDest, "METROS", Text16v.Text, 1, -1, vbTextCompare)
        FormDest = Replace(FormDest, "TRENZAS", Text7v.Text, 1, -1, vbTextCompare)
        FormDest = Replace(FormDest, "VOLUMEN_HORMIGON", Text4v.Text, 1, -1, vbTextCompare)
        FormDest = Replace(FormDest, "KGS_ESPIRAL", Text9v.Text, 1, -1, vbTextCompare)
        FormDest = Replace(FormDest, "BLOQUETES", Text10v.Text, 1, -1, vbTextCompare)
    End If
    If FormDest <> "" Then
        FormDest = APunto(FormDest)
    
        Set R = DB.OpenRecordset("Select " & FormDest & " as Rdo from Materiales")
        If R.RecordCount > 0 Then
            R.MoveFirst
            Text12v.Text = R("Rdo")
        End If
        Set R = Nothing
    End If
End Sub


Private Sub Guardar()
    If Image1.Visible = True Then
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
        
    DimArt.Index = "Articulo"
    DimArt.Seek "=", Combo1.Tag
    If DimArt.NoMatch Then
        DimArt.AddNew
        DimArt("Articulo") = Combo1.Tag
    Else
        DimArt.Edit
    End If
    If Text1 <> "" Then DimArt("Longitud_Base") = Text1
    If Combo2.Tag <> "" Then DimArt("Long_Uni_Base") = Combo2.Tag
    If Text2 <> "" Then DimArt("Rotura_Base") = Text2
    If Combo3.Tag <> "" Then DimArt("Rot_Uni_Base") = Combo3.Tag
    If Text3 <> "" Then DimArt("Diametro_Cima_Base") = Text3
    If Combo4.Tag <> "" Then DimArt("DiamC_Uni_Base") = Combo4.Tag
    If Text8 <> "" Then DimArt("Diametro_Base_Base") = Text8
    If Combo7.Tag <> "" Then DimArt("DiamB_Uni_Base") = Combo7.Tag
    If Text11 <> "" Then DimArt("Factor_Diam_Base") = Text11
    If Text4 <> "" Then DimArt("Vol_Hormigon_Base") = Text4
    If Combo5.Tag <> "" Then DimArt("VolH_Uni_Base") = Combo5.Tag
    If Text5 <> "" Then DimArt("Peso_Base") = Text5
    If Combo6.Tag <> "" Then DimArt("Peso_Uni_Base") = Combo6.Tag
    If Text6 <> "" Then DimArt("Factor_Peso_Base") = Text6
    If Text7 <> "" Then DimArt("Trenzas_Base") = Text7
    If Text10 <> "" Then DimArt("Bloquetes_Base") = Text10
    If Text9 <> "" Then DimArt("Kgs_Espiral_Base") = Text9
    'Cálculo variable
    If Text1v <> "" Then DimArt("Longitud_Ult") = Text1v
    If Combo2v.Tag <> "" Then DimArt("Long_Uni_Ult") = Combo2v.Tag
    If Text2v <> "" Then DimArt("Rotura_Ult") = Text2v
    If Combo3v.Tag <> "" Then DimArt("Rot_Uni_Ult") = Combo3v.Tag
    If Text3v <> "" Then DimArt("Diametro_Cima_Ult") = Text3v
    If Combo4v.Tag <> "" Then DimArt("DiamC_Uni_Ult") = Combo4v.Tag
    If Text8v <> "" Then DimArt("Diametro_Base_Ult") = Text8v
    If Combo7v.Tag <> "" Then DimArt("DiamB_Uni_Ult") = Combo7v.Tag
    If Text11v <> "" Then DimArt("Factor_Diam_Ult") = Text11v
    If Text4v <> "" Then DimArt("Vol_Hormigon_Ult") = Text4v
    If Combo5v.Tag <> "" Then DimArt("VolH_Uni_Ult") = Combo5v.Tag
    If Text5v <> "" Then DimArt("Peso_Ult") = Text5v
    If Combo6v.Tag <> "" Then DimArt("Peso_Uni_Ult") = Combo6v.Tag
    If Text6v <> "" Then DimArt("Factor_Peso_Ult") = Text6v
    If Text7v <> "" Then DimArt("Trenzas_Ult") = Text7v
    If Text10v <> "" Then DimArt("Bloquetes_Ult") = Text10v
    If Text9v <> "" Then DimArt("Kgs_Espiral_Ult") = Text9v
    DimArt.Update
    
    GuardarInsumos
    GuardarTotales
    
    cmdCancel_Click
End Sub

Private Sub GuardarInsumos()
    DB.Execute "Delete * from ARTICULOS_INSUMOS where ARTICULO = " & Combo1.Tag
    For F = 0 To mFils - 1
        InsArt.AddNew
        InsArt("Articulo") = Combo1.Tag
        InsArt("Material") = Matriz(6, F)
        If Matriz(7, F) <> "" Then InsArt("Cant_Fe") = Matriz(7, F)
        If Matriz(8, F) <> "" Then InsArt("Metros_Fe") = Matriz(8, F)
        If Matriz(2, F) <> "" Then InsArt("Cantidad") = Matriz(2, F)
        If Matriz(3, F) <> "" Then InsArt("IdUnidad") = Matriz(3, F)
        If Matriz(4, F) <> "" Then InsArt("Pcio_Unit") = Matriz(4, F)
        If Matriz(5, F) <> "" Then InsArt("Pcio_Total") = Matriz(5, F)
        If Matriz(10, F) <> "" Then InsArt("Es_MObra") = Matriz(10, F)
        InsArt.Update
    Next F
    DB.Execute "Delete * from ARTICULOS_INSUMOS_ULT where ARTICULO = " & Combo1.Tag
    For F = 0 To mFilsV - 1
        InsArtV.AddNew
        InsArtV("Articulo") = Combo1.Tag
        InsArtV("Material") = MatrizV(6, F)
        If MatrizV(7, F) <> "" Then InsArtV("Cant_Fe") = MatrizV(7, F)
        If MatrizV(8, F) <> "" Then InsArtV("Metros_Fe") = MatrizV(8, F)
        If MatrizV(2, F) <> "" Then InsArtV("Cantidad") = MatrizV(2, F)
        If MatrizV(3, F) <> "" Then InsArtV("IdUnidad") = MatrizV(3, F)
        If MatrizV(4, F) <> "" Then InsArtV("Pcio_Unit") = MatrizV(4, F)
        If MatrizV(5, F) <> "" Then InsArtV("Pcio_Total") = MatrizV(5, F)
        If MatrizV(10, F) <> "" Then InsArtV("Es_MObra") = MatrizV(10, F)
        InsArtV.Update
    Next F
End Sub

Private Sub GuardarTotales()
    TotArt.Index = "Articulo"
    TotArt.Seek "=", Combo1.Tag
    If TotArt.NoMatch Then
        TotArt.AddNew
        TotArt("Articulo") = Combo1.Tag
    Else
        TotArt.Edit
    End If
    If Text15 <> "" Then TotArt("Subtotal1_Base") = Text15
    If Text20 <> "" Then TotArt("Gtos_Grales_xUni_Base") = Text20
    If Text19 <> "" Then TotArt("GGrales_xUni_Porc_Base") = Text19
    If Text21 <> "" Then TotArt("Impuestos_Base") = Text21
    If Text25 <> "" Then TotArt("Impuestos_Porc_Base") = Text25
    If Text27 <> "" Then TotArt("Amort_xUni_Porc_Base") = Text27
    If Text26 <> "" Then TotArt("Amort_xUni_Base") = Text26
    If Text22 <> "" Then TotArt("Subtotal2_Base") = Text22
    If Text28 <> "" Then TotArt("Imprevistos_Base") = Text28
    If Text29 <> "" Then TotArt("Imprevistos_Porc_Base") = Text29
    If Text30 <> "" Then TotArt("Beneficio_Base") = Text30
    If Text31 <> "" Then TotArt("Beneficio_Porc_Base") = Text31
    If Text23 <> "" Then TotArt("Total_Base") = Text23
    If Text24 <> "" Then TotArt("Flete_Base") = Text24
    If Text32 <> "" Then TotArt("Valor_Final_Base") = Text32
    
    If txtCP <> "" Then TotArt("Cantidad_Producida") = txtCP
    If Text15v <> "" Then TotArt("Subtotal1_Ult") = Text15v
    If Text20v <> "" Then TotArt("Gtos_Grales_xUni_Ult") = Text20v
    If Text19v <> "" Then TotArt("GGrales_xUni_Porc_Ult") = Text19v
    If Text21v <> "" Then TotArt("Impuestos_Ult") = Text21v
    If Text25v <> "" Then TotArt("Impuestos_Porc_Ult") = Text25v
    If Text27v <> "" Then TotArt("Amort_xUni_Porc_Ult") = Text27v
    If Text26v <> "" Then TotArt("Amort_xUni_Ult") = Text26v
    If Text22v <> "" Then TotArt("Subtotal2_Ult") = Text22v
    If Text28v <> "" Then TotArt("Imprevistos_Ult") = Text28v
    If Text29v <> "" Then TotArt("Imprevistos_Porc_Ult") = Text29v
    If Text30v <> "" Then TotArt("Beneficio_Ult") = Text30v
    If Text31v <> "" Then TotArt("Beneficio_Porc_Ult") = Text31v
    If Text23v <> "" Then TotArt("Total_Ult") = Text23v
    If Text24v <> "" Then TotArt("Flete_Ult") = Text24v
    If Text32v <> "" Then TotArt("Valor_Final_Ult") = Text32v
    
    TotArt.Update
End Sub


Private Sub Limpiar()
    Image1.Visible = False
    For Each Control In Me.Controls
       If TypeOf Control Is ComboBox Then
            Control.Text = "": Control.Tag = ""
       ElseIf TypeOf Control Is CheckBox Then
            Control.Value = 0
       ElseIf TypeOf Control Is TextBox Then
            Control.Text = ""
       End If
    Next Control
    
    Combo1.Clear
    
    Text6 = 2280          'Factor peso
    Text6v = 2280
    Text11 = Format(1.5, "#.#") 'Factor diámetro base
    Text11v = Format(1.5, "#.#")
    txtCP = 1             'Cantidad producida
    
    'Unidades x defecto
    Combo2.Text = "MTS": Combo2v.Text = "MTS"
    Combo3.Text = "KGS": Combo3v.Text = "KGS"
    Combo4.Text = "CMS": Combo4v.Text = "CMS"
    Combo5.Text = "MT3": Combo5v.Text = "MT3"
    Combo6.Text = "KGS": Combo6v.Text = "KGS"
    Combo7.Text = "CMS": Combo7v.Text = "CMS"
      
    '----------------------------------------------------------------------------
    'Los gastos van en cero y en este orden porque si no dan error las fórmulas
    Text28.Text = 0
    Text30.Text = 0
    Text15.Text = 0
    Text22.Text = 0
    Text23.Text = 0
    Text24.Text = 0
    Text32.Text = 0
    Text28v.Text = 0
    Text30v.Text = 0
    Text15v.Text = 0
    Text22v.Text = 0
    Text23v.Text = 0
    Text24v.Text = 0
    Text32v.Text = 0
    '----------------------------
      
    SSTab1.Tab = 1
    StatusBar1.SimpleText = ""
    
    Erase Matriz()
    mFils = -1
    mCols = 10
    DBGrid1.Refresh
    
    Erase MatrizV()
    mFilsV = -1
    mColsV = 10
    DBGridV.Refresh
    Option1(1).Value = True
End Sub


Private Sub LimpiarItem()
    Op = ""
    esMO = False
    StatusBar1.SimpleText = ""
    Combo8.Text = "": Combo8.Tag = ""
    Combo9.Text = "": Combo9.Tag = ""
    Text12 = ""
    Text13 = ""
    Text14 = ""
    Text16 = ""
    Text17 = ""
End Sub
Private Sub LimpiarItemV()
    OpV = ""
    esMOv = False
    StatusBar1.SimpleText = ""
    Combo8v.Text = "": Combo8v.Tag = ""
    Combo9v.Text = "": Combo9v.Tag = ""
    Text12v = ""
    Text13v = ""
    Text14v = ""
    Text16v = ""
    Text17v = ""
End Sub



Private Sub Renumerar()
    For fr = 0 To mFils - 1
        Matriz(0, fr) = fr + 1
    Next fr
    DBGrid1.Refresh
End Sub


Private Sub RenumerarV()
    For fr = 0 To mFilsV - 1
        MatrizV(0, fr) = fr + 1
    Next fr
    DBGridV.Refresh
End Sub

Private Sub SetFields(Estado)
    Combo8.Enabled = Estado
    Combo9.Enabled = Estado
    Text12.Enabled = Estado
    Text13.Enabled = Estado
    Text14.Enabled = Estado
    cmdSI.Enabled = Estado
    cmdNO.Enabled = Estado
End Sub
Private Sub SetFieldsV(Estado)
    Combo8v.Enabled = Estado
    Combo9v.Enabled = Estado
    Text12v.Enabled = Estado
    Text13v.Enabled = Estado
    Text14v.Enabled = Estado
    cmdSIv.Enabled = Estado
    cmdNOv.Enabled = Estado
End Sub


Private Sub TraerDatos()
    'Cálculo base
    If DimArt("Longitud_Base") <> "" Then Text1 = DimArt("Longitud_Base")
    If DimArt("Long_Uni_Base") <> "" Then Traigo Me, "Unidades", "IdUnidad", DimArt("Long_Uni_Base"), "IdUnidad", Combo2
    If DimArt("Rotura_Base") <> "" Then Text2 = DimArt("Rotura_Base")
    If DimArt("Rot_Uni_Base") <> "" Then Traigo Me, "Unidades", "IdUnidad", DimArt("Rot_Uni_Base"), "IdUnidad", Combo3
    If DimArt("Diametro_Cima_Base") <> "" Then Text3 = DimArt("Diametro_Cima_Base")
    If DimArt("DiamC_Uni_Base") <> "" Then Traigo Me, "Unidades", "IdUnidad", DimArt("DiamC_Uni_Base"), "IdUnidad", Combo4
    If DimArt("Diametro_Base_Base") <> "" Then Text8 = DimArt("Diametro_Base_Base")
    If DimArt("DiamB_Uni_Base") <> "" Then Traigo Me, "Unidades", "IdUnidad", DimArt("DiamB_Uni_Base"), "IdUnidad", Combo7
    If DimArt("Factor_Diam_Base") <> "" Then Text11 = DimArt("Factor_Diam_Base")
    If DimArt("Vol_Hormigon_Base") <> "" Then Text4 = DimArt("Vol_Hormigon_Base")
    If DimArt("VolH_Uni_Base") <> "" Then Traigo Me, "Unidades", "IdUnidad", DimArt("VolH_Uni_Base"), "IdUnidad", Combo5
    If DimArt("Peso_Base") <> "" Then Text5 = DimArt("Peso_Base")
    If DimArt("Peso_Uni_Base") <> "" Then Traigo Me, "Unidades", "IdUnidad", DimArt("Peso_Uni_Base"), "IdUnidad", Combo6
    If DimArt("Factor_Peso_Base") <> "" Then Text6 = DimArt("Factor_Peso_Base")
    If DimArt("Trenzas_Base") <> "" Then Text7 = DimArt("Trenzas_Base")
    If DimArt("Bloquetes_Base") <> "" Then Text10 = DimArt("Bloquetes_Base")
    If DimArt("Kgs_Espiral_Base") <> "" Then Text9 = DimArt("Kgs_Espiral_Base")
    'Cálculo variable
    If DimArt("Longitud_Ult") <> "" Then Text1v = DimArt("Longitud_Ult")
    If DimArt("Long_Uni_Ult") <> "" Then Traigo Me, "Unidades", "IdUnidad", DimArt("Long_Uni_Ult"), "IdUnidad", Combo2v
    If DimArt("Rotura_Ult") <> "" Then Text2v = DimArt("Rotura_Ult")
    If DimArt("Rot_Uni_Ult") <> "" Then Traigo Me, "Unidades", "IdUnidad", DimArt("Rot_Uni_Ult"), "IdUnidad", Combo3v
    If DimArt("Diametro_Cima_Ult") <> "" Then Text3v = DimArt("Diametro_Cima_Ult")
    If DimArt("DiamC_Uni_Ult") <> "" Then Traigo Me, "Unidades", "IdUnidad", DimArt("DiamC_Uni_Ult"), "IdUnidad", Combo4v
    If DimArt("Diametro_Base_Ult") <> "" Then Text8v = DimArt("Diametro_Base_Ult")
    If DimArt("DiamB_Uni_Ult") <> "" Then Traigo Me, "Unidades", "IdUnidad", DimArt("DiamB_Uni_Ult"), "IdUnidad", Combo7v
    If DimArt("Factor_Diam_Ult") <> "" Then Text11v = DimArt("Factor_Diam_Ult")
    If DimArt("Vol_Hormigon_Ult") <> "" Then Text4v = DimArt("Vol_Hormigon_Ult")
    If DimArt("VolH_Uni_Ult") <> "" Then Traigo Me, "Unidades", "IdUnidad", DimArt("VolH_Uni_Ult"), "IdUnidad", Combo5v
    If DimArt("Peso_Ult") <> "" Then Text5v = DimArt("Peso_Ult")
    If DimArt("Peso_Uni_Ult") <> "" Then Traigo Me, "Unidades", "IdUnidad", DimArt("Peso_Uni_Ult"), "IdUnidad", Combo6v
    If DimArt("Factor_Peso_Ult") <> "" Then Text6v = DimArt("Factor_Peso_Ult")
    If DimArt("Trenzas_Ult") <> "" Then Text7v = DimArt("Trenzas_Ult")
    If DimArt("Bloquetes_Ult") <> "" Then Text10v = DimArt("Bloquetes_Ult")
    If DimArt("Kgs_Espiral_Ult") <> "" Then Text9v = DimArt("Kgs_Espiral_Ult")
    
    TraerInsumos
    TraerTotales
End Sub
Private Sub TraerInsumos()
    Text15 = 0
    mFils = -1
    Erase Matriz
    xCons = "Detalle_Insumos"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Art = Combo1.Tag
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils = Snp.RecordCount
        ReDim Matriz(mCols, mFils)
        For i = 0 To mFils - 1
            Matriz(0, i) = i + 1
            Matriz(1, i) = Snp("Descripcion")
            Matriz(2, i) = Snp("Cantidad")
            Matriz(3, i) = Snp("IdUnidad")
            Matriz(4, i) = Snp("Pcio_Unit")
            'Matriz(5, i) = Snp("Pcio_Total")
            Matriz(6, i) = Snp("Material")
            Matriz(7, i) = Snp("Cant_Fe")
            Matriz(8, i) = Snp("Metros_Fe")
            Matriz(9, i) = Snp("Formula_Costo_DT10")
            Matriz(10, i) = Snp("Es_MObra")
            'Calculo precio total (las columnas no llevan formula)
            Matriz(5, i) = Round(Matriz(2, i) * Matriz(4, i), 3)
            Text15 = Text15 + Matriz(5, i)

            If i < mFils - 1 Then Snp.MoveNext
        Next i
    End If
    DBGrid1.Enabled = True
    DBGrid1.Refresh
    Screen.MousePointer = 0
    Set Snp = Nothing
    
    Text15v = 0
    mFilsV = -1
    Erase MatrizV
    Set Snp = Nothing
    xCons = "Detalle_Insumos_Ult"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Art = Combo1.Tag
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFilsV = Snp.RecordCount
        ReDim MatrizV(mColsV, mFilsV)
        For i = 0 To mFilsV - 1
            MatrizV(0, i) = i + 1
            MatrizV(1, i) = Snp("Descripcion")
            MatrizV(2, i) = Snp("Cantidad")
            MatrizV(3, i) = Snp("IdUnidad")
            MatrizV(4, i) = Snp("Pcio_Unit")
            'MatrizV(5, i) = Snp("Pcio_Total")
            MatrizV(6, i) = Snp("Material")
            MatrizV(7, i) = Snp("Cant_Fe")
            MatrizV(8, i) = Snp("Metros_Fe")
            MatrizV(9, i) = Snp("Formula_Costo_DT10")
            MatrizV(10, i) = Snp("Es_MObra")
            'Calculo precio total
            MatrizV(5, i) = Round(MatrizV(2, i) * MatrizV(4, i), 3)
            Text15v = Text15v + MatrizV(5, i)

            If i < mFilsV - 1 Then Snp.MoveNext
        Next i
    End If
    DBGridV.Enabled = True
    DBGridV.Refresh
    Screen.MousePointer = 0
    Set Snp = Nothing
End Sub

Private Sub TraerTotales()
    TotArt.Index = "Articulo"
    TotArt.Seek "=", Combo1.Tag
    If Not TotArt.NoMatch Then
        If TotArt("GGrales_xUni_Porc_Base") <> "" Then Text19 = TotArt("GGrales_xUni_Porc_Base")
        If TotArt("Impuestos_Porc_Base") <> "" Then Text25 = TotArt("Impuestos_Porc_Base")
        If TotArt("Amort_xUni_Porc_Base") <> "" Then Text27 = TotArt("Amort_xUni_Porc_Base")
        If TotArt("Imprevistos_Porc_Base") <> "" Then Text29 = TotArt("Imprevistos_Porc_Base")
        If TotArt("Beneficio_Porc_Base") <> "" Then Text31 = TotArt("Beneficio_Porc_Base")
        'If TotArt("Subtotal1_Base") <> "" Then Text15 = TotArt("Subtotal1_Base")
        'If TotArt("Gtos_Grales_xUni_Base") <> "" Then Text20 = TotArt("Gtos_Grales_xUni_Base")
        'If TotArt("Impuestos_Base") <> "" Then Text21 = TotArt("Impuestos_Base")
        'If TotArt("Subtotal2_Base") <> "" Then Text22 = TotArt("Subtotal2_Base")
        'If TotArt("Imprevistos_Base") <> "" Then Text28 = TotArt("Imprevistos_Base")
        'If TotArt("Beneficio_Base") <> "" Then Text30 = TotArt("Beneficio_Base")
        'If TotArt("Total_Base") <> "" Then Text23 = TotArt("Total_Base")
        'If TotArt("Flete_Base") <> "" Then Text24 = TotArt("Flete_Base")
        'If TotArt("Valor_Final_Base") <> "" Then Text32 = TotArt("Valor_Final_Base")
        
        If TotArt("Cantidad_Producida") <> "" Then txtCP = TotArt("Cantidad_Producida")
        If TotArt("GGrales_xUni_Porc_Ult") <> "" Then Text19v = TotArt("GGrales_xUni_Porc_Ult")
        If TotArt("Impuestos_Porc_Ult") <> "" Then Text25v = TotArt("Impuestos_Porc_Ult")
        If TotArt("Amort_xUni_Porc_Ult") <> "" Then Text27v = TotArt("Amort_xUni_Porc_Ult")
        If TotArt("Imprevistos_Porc_Ult") <> "" Then Text29v = TotArt("Imprevistos_Porc_Ult")
        If TotArt("Beneficio_Porc_Ult") <> "" Then Text31v = TotArt("Beneficio_Porc_Ult")
        'If TotArt("Subtotal1_Ult") <> "" Then Text15v = TotArt("Subtotal1_Ult")
        'If TotArt("Gtos_Grales_xUni_Ult") <> "" Then Text20v = TotArt("Gtos_Grales_xUni_Ult")
        'If TotArt("Impuestos_Ult") <> "" Then Text21v = TotArt("Impuestos_Ult")
        'If TotArt("Subtotal2_Ult") <> "" Then Text22v = TotArt("Subtotal2_Ult")
        'If TotArt("Imprevistos_Ult") <> "" Then Text28v = TotArt("Imprevistos_Ult")
        'If TotArt("Beneficio_Ult") <> "" Then Text30v = TotArt("Beneficio_ULt")
        'If TotArt("Total_Ult") <> "" Then Text23v = TotArt("Total_Ult")
        'If TotArt("Flete_Ult") <> "" Then Text24v = TotArt("Flete_Ult")
        'If TotArt("Valor_Final_Ult") <> "" Then Text32v = TotArt("Valor_Final_Ult")
    End If
End Sub

Private Sub Validar()

End Sub

Private Sub ValidarItemV()
    Valido Me, "Materiales", "Descripcion", Combo8v.Text, "Codigo", Combo8v
    If EncontroVal = 1 Then
        Combo8v.Text = ""
        Combo8v.Tag = ""
        Combo8v.SetFocus
        Exit Sub
    End If
    If Text12v = "" Then
        EncontroVal = 1
        Text12v.SetFocus
        Exit Sub
    Else
        If Not IsNumeric(Text12v) Then
            EncontroVal = 12
            Text12v = ""
            Text12v.SetFocus
            Exit Sub
        End If
    End If
    Valido Me, "Unidades", "IdUnidad", Combo9v.Text, "IdUnidad", Combo9v
    If EncontroVal = 1 Then
        Combo9v.Text = ""
        Combo9v.Tag = ""
        Combo9v.SetFocus
        Exit Sub
    End If
    If Text13v = "" Then
        EncontroVal = 1
        Text13v.SetFocus
        Exit Sub
    Else
        If Not IsNumeric(Text13v) Then
            EncontroVal = 1
            Text13v = ""
            Text13v.SetFocus
            Exit Sub
        End If
    End If
    If Text14v = "" Then
        EncontroVal = 1
        Text14v.SetFocus
        Exit Sub
    End If
End Sub

Private Sub cmdAdd_Click()
    SetFields True
    LimpiarItem
    Op = "A"
    Combo8.SetFocus
End Sub

Private Sub cmdAddV_Click()
    SetFieldsV True
    LimpiarItemV
    OpV = "A"
    Combo8v.SetFocus
End Sub


Private Sub cmdBase_Click()
    R = MsgBox("¿Confirma traer los datos del cómputo base?", 36)
    If R = vbYes Then
        'Datos generales
        Text1v = Text1
        Text2v = Text2
        Text3v = Text3
        Text4v = Text4
        Text5v = Text5
        Text6v = Text6
        Text7v = Text7
        Text8v = Text8
        Text9v = Text9
        Text10v = Text10
        Text11v = Text11
        
        Combo2v.Text = Combo2.Text: Combo2v.Tag = Combo2.Tag
        Combo3v.Text = Combo3.Text: Combo3v.Tag = Combo3.Tag
        Combo4v.Text = Combo4.Text: Combo4v.Tag = Combo4.Tag
        Combo5v.Text = Combo5.Text: Combo5v.Tag = Combo5.Tag
        Combo6v.Text = Combo6.Text: Combo6v.Tag = Combo6.Tag
        Combo7v.Text = Combo7.Text: Combo7v.Tag = Combo7.Tag
        
        txtCP = 1
        'Insumos
        Erase MatrizV
        mFilsV = mFils
        ReDim MatrizV(mColsV, mFilsV)
        For i = 0 To mFilsV - 1
            MatrizV(0, i) = Matriz(0, i)
            MatrizV(1, i) = Matriz(1, i)
            MatrizV(2, i) = Matriz(2, i)
            MatrizV(3, i) = Matriz(3, i)
            MatrizV(4, i) = Matriz(4, i)
            MatrizV(5, i) = Matriz(5, i)
            MatrizV(6, i) = Matriz(6, i)
            MatrizV(7, i) = Matriz(7, i)
            MatrizV(8, i) = Matriz(8, i)
            MatrizV(9, i) = Matriz(9, i)
            MatrizV(10, i) = Matriz(10, i)
        Next i
        DBGridV.Refresh
        
        'Totales
        Text15v = Text15
        Text19v = Text19
        Text20v = Text20
        Text21v = Text21
        Text22v = Text22
        Text23v = Text23
        Text24v = Text24
        Text25v = Text25
        Text26v = Text26
        Text27v = Text27
        Text28v = Text28
        Text29v = Text29
        Text30v = Text30
        Text31v = Text31
        Text32v = Text32
        
    End If
End Sub

Private Sub cmdCancel_Click()
    Limpiar
    SetButtons False
    SetButtonsV False
    SetFields False
    SetFieldsV False
    Combo1.SetFocus
End Sub

Private Sub cmdDel_Click()
    Op = "B"
    Text18 = ""
    Frame2.Visible = True
    Text18.SetFocus
End Sub

Private Sub cmdDelV_Click()
    OpV = "B"
    Text18v = ""
    Frame2v.Visible = True
    Text18v.SetFocus
End Sub


Private Sub cmdEdit_Click()
    Op = "M"
    Text18 = ""
    Frame2.Visible = True
    Text18.SetFocus
End Sub

Private Sub cmdEditV_Click()
    OpV = "M"
    Text18v = ""
    Frame2v.Visible = True
    Text18v.SetFocus
End Sub


Private Sub cmdElim_Click()
    If InStr(Permiso, "B") = 0 Then
        MsgBox "No tiene autorización para dar de Baja", vbCritical
        Exit Sub
    End If
        
    R = MsgBox("¿Confirma la eliminación del cálculo de " & Combo1.Text & "?", 36)
    If R = 6 Then
        DB.Execute "Delete * from ARTICULOS_DIMENSIONES where ARTICULO = " & Combo1.Tag
        DB.Execute "Delete * from ARTICULOS_INSUMOS where ARTICULO = " & Combo1.Tag
        DB.Execute "Delete * from ARTICULOS_INSUMOS_ULT where ARTICULO = " & Combo1.Tag
        DB.Execute "Delete * from ARTICULOS_TOTALES where ARTICULO = " & Combo1.Tag
    End If
    cmdCancel_Click
End Sub

Private Sub cmdGuard_Click()
    EncontroVal = 0
    Validar
    If EncontroVal = 0 Then Guardar
End Sub

Private Sub cmdImp_Click()
    If Combo1.Tag = "" Then Exit Sub
    If InStr(Permiso, "I") = 0 Then
        MsgBox "No tiene autorización para Imprimir", vbCritical
        Exit Sub
    End If
 
    IM.Execute "Delete * from IMPRESION"
    Set tbImp = IM.OpenRecordset("IMPRESION")
    
    If Option1(1).Value = True Then
        For linea = 0 To mFilsV - 1
            tbImp.AddNew
            'Cabecera
            tbImp("0") = Combo1.Text
            tbImp("1") = txtCP
            If Text1v <> "" Then tbImp("2") = Text1v & " " & Combo2v.Text
            If Text2v <> "" Then tbImp("3") = Text2v & " " & Combo3v.Text
            If Text3v <> "" Then tbImp("4") = Text3v & " " & Combo4v.Text
            If Text4v <> "" Then tbImp("5") = Text4v & " " & Combo5v.Text
            If Text5v <> "" Then tbImp("6") = Text5v & " " & Combo6v.Text
            If Text7v <> "" Then tbImp("7") = Text7v
            If Text8v <> "" Then tbImp("8") = Text8v & " " & Combo7v.Text
            If Text9v <> "" Then tbImp("9") = Text9v
            If Text10v <> "" Then tbImp("10") = Text10v
            'Detalle
            tbImp("11") = MatrizV(1, linea)
            tbImp("12") = APunto(MatrizV(2, linea))
            tbImp("30") = MatrizV(3, linea)
            tbImp("13") = APunto(MatrizV(4, linea))
            tbImp("14") = APunto(MatrizV(5, linea))
            'Totales
            If Text15v <> "" Then tbImp("15") = APunto(Format(Text15v, "$###,###,###0.000"))
            If Text19v <> "" Then tbImp("16") = Text19v
            If Text20v <> "" Then tbImp("17") = APunto(Format(Text20v, "#,###,###0.000"))
            If Text25v <> "" Then tbImp("18") = Text25v
            If Text21v <> "" Then tbImp("19") = APunto(Format(Text21v, "#,###,###0.000"))
            If Text27v <> "" Then tbImp("20") = Text27v
            If Text26v <> "" Then tbImp("21") = APunto(Format(Text26v, "#,###,###0.000"))
            If Text22v <> "" Then tbImp("22") = APunto(Format(Text22v, "$###,###,###0.000"))
            If Text29v <> "" Then tbImp("23") = Text29v
            If Text28v <> "" Then tbImp("24") = APunto(Format(Text28v, "###,###,###0.000"))
            If Text31v <> "" Then tbImp("25") = Text31v
            If Text30v <> "" Then tbImp("26") = APunto(Format(Text30v, "###,###,###0.000"))
            If Text23v <> "" Then tbImp("27") = APunto(Format(Text23v, "$###,###,###0.000"))
            If Text24v <> "" Then tbImp("28") = APunto(Format(Text24v, "###,###,###0.000"))
            If Text32v <> "" Then tbImp("29") = APunto(Format(Text32v, "$###,###,###0.000"))
            
            tbImp.Update
        Next linea
    Else
        For linea = 0 To mFils - 1
            tbImp.AddNew
            'Cabecera
            tbImp("0") = Combo1.Text
            tbImp("1") = 1
            If Text1 <> "" Then tbImp("2") = Text1 & " " & Combo2.Text
            If Text2 <> "" Then tbImp("3") = Text2 & " " & Combo3.Text
            If Text3 <> "" Then tbImp("4") = Text3 & " " & Combo4.Text
            If Text4 <> "" Then tbImp("5") = Text4 & " " & Combo5.Text
            If Text5 <> "" Then tbImp("6") = Text5 & " " & Combo6.Text
            If Text7 <> "" Then tbImp("7") = Text7
            If Text8 <> "" Then tbImp("8") = Text8 & " " & Combo7.Text
            If Text9 <> "" Then tbImp("9") = Text9
            If Text10 <> "" Then tbImp("10") = Text10
            'Detalle
            tbImp("11") = Matriz(1, linea)
            tbImp("12") = APunto(Matriz(2, linea))
            tbImp("30") = Matriz(3, linea)
            tbImp("13") = APunto(Matriz(4, linea))
            tbImp("14") = APunto(Matriz(5, linea))
            'Totales
            If Text15 <> "" Then tbImp("15") = APunto(Format(Text15, "$###,###,###0.000"))
            If Text19 <> "" Then tbImp("16") = Text19
            If Text20 <> "" Then tbImp("17") = APunto(Format(Text20, "#,###,###0.000"))
            If Text25 <> "" Then tbImp("18") = Text25
            If Text21 <> "" Then tbImp("19") = APunto(Format(Text21, "#,###,###0.000"))
            If Text27 <> "" Then tbImp("20") = Text27
            If Text26 <> "" Then tbImp("21") = APunto(Format(Text26, "#,###,###0.000"))
            If Text22 <> "" Then tbImp("22") = APunto(Format(Text22, "$###,###,###0.000"))
            If Text29 <> "" Then tbImp("23") = Text29
            If Text28 <> "" Then tbImp("24") = APunto(Format(Text28, "###,###,###0.000"))
            If Text31 <> "" Then tbImp("25") = Text31
            If Text30 <> "" Then tbImp("26") = APunto(Format(Text30, "###,###,###0.000"))
            If Text23 <> "" Then tbImp("27") = APunto(Format(Text23, "$###,###,###0.000"))
            If Text24 <> "" Then tbImp("28") = APunto(Format(Text24, "###,###,###0.000"))
            If Text32 <> "" Then tbImp("29") = APunto(Format(Text32, "$###,###,###0.000"))
            
            tbImp.Update
        Next linea
    End If
    Listado "\Costos\CostoCol", CrystalReport1
End Sub

Private Sub cmdMO_Click()
    R = MsgBox("¿Confirma agregar mano de obra?", 36)
    If R = vbYes Then
        SetFields True
        LimpiarItem
        Op = "A"
        esMO = True
        'Como es mano de obra busco el precio
        Set p = DB.OpenRecordset("Select COSTO_MOBRA from ARTICULOS_TIPOS where IdTipo_Articulo = 21")
        If p.RecordCount > 0 Then Text13 = p("Costo_MObra")
        Set p = Nothing
        
        Combo8.Text = "MANO DE OBRA"
        Combo8.SetFocus
    End If
End Sub

Private Sub cmdMOv_Click()
    R = MsgBox("¿Confirma agregar mano de obra?", 36)
    If R = vbYes Then
        SetFieldsV True
        LimpiarItemV
        OpV = "A"
        esMOv = True
        'Como es mano de obra busco el precio
        Set p = DB.OpenRecordset("Select COSTO_MOBRA from ARTICULOS_TIPOS where IdTipo_Articulo = 21")
        If p.RecordCount > 0 Then Text13v = p("Costo_MObra")
        Set p = Nothing
        
        Combo8v.Text = "MANO DE OBRA"
        Combo8v.SetFocus
    End If
End Sub

Private Sub cmdNO_Click()
    SetFields False
    LimpiarItem
    cmdAdd.SetFocus
End Sub

Private Sub cmdNOv_Click()
    SetFieldsV False
    LimpiarItemV
    cmdAddV.SetFocus
End Sub


Private Sub cmdRecalc_Click()
    Text5v = CDbl(Text4v) * CDbl(Text6v) * CDbl(txtCP)
    
    Text15v = 0
    For fr = 0 To mFilsV - 1
        FormOrig = MatrizV(9, fr)
        FormDest = FormOrig

        If FormDest <> "" Then
            FormDest = Replace(FormDest, "CANTIDAD_PRODUCIDA", txtCP, 1, -1, vbTextCompare)
            
            If MatrizV(7, fr) = "" Then
                FormDest = Replace(FormDest, "CANTIDAD", MatrizV(2, fr), 1, -1, vbTextCompare)
            Else
                If MatrizV(7, fr) = 0 Then
                    FormDest = Replace(FormDest, "CANTIDAD", MatrizV(2, fr), 1, -1, vbTextCompare)
                Else
                    FormDest = Replace(FormDest, "CANTIDAD", MatrizV(7, fr), 1, -1, vbTextCompare)
                End If
            End If
            'FormDest = Replace(FormDest, "CANTIDAD", MatrizV(7, fr), 1, -1, vbTextCompare)
            FormDest = Replace(FormDest, "DIAMETRO_BASE", Text8v.Text, 1, -1, vbTextCompare)
            FormDest = Replace(FormDest, "LONGITUD", Text1v.Text, 1, -1, vbTextCompare)
            FormDest = Replace(FormDest, "METROS", MatrizV(8, fr), 1, -1, vbTextCompare)
            FormDest = Replace(FormDest, "TRENZAS", Text7v.Text, 1, -1, vbTextCompare)
            FormDest = Replace(FormDest, "VOLUMEN_HORMIGON", Text4v.Text, 1, -1, vbTextCompare)
            FormDest = Replace(FormDest, "KGS_ESPIRAL", Text9v.Text, 1, -1, vbTextCompare)
            FormDest = Replace(FormDest, "BLOQUETES", Text10v.Text, 1, -1, vbTextCompare)
        End If
        If FormDest <> "" Then
            FormDest = APunto(FormDest)
        
            Set R = DB.OpenRecordset("Select " & FormDest & " as Rdo from Materiales")
            If R.RecordCount > 0 Then
                R.MoveFirst
                MatrizV(2, fr) = Round(R("Rdo"), 3)
                MatrizV(5, fr) = Round(MatrizV(2, fr) * MatrizV(4, fr), 3)
            End If
            Set R = Nothing
        End If
        Text15v = CDbl(Text15v) + (MatrizV(5, fr))
    Next fr
    DBGridV.Refresh
End Sub

Private Sub cmdSI_Click()
    EncontroVal = 0
    ValidarItem
    If EncontroVal = 0 Then
        AgregarItem
        LimpiarItem
        Frame2.Visible = False
        Text18 = ""
        SetFields False
        cmdAdd.SetFocus
    End If
End Sub


Private Sub cmdSIv_Click()
    EncontroVal = 0
    ValidarItemV
    If EncontroVal = 0 Then
        AgregarItemV
        LimpiarItemV
        Frame2v.Visible = False
        Text18v = ""
        SetFieldsV False
        cmdAddV.SetFocus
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
        Fil = "IdTipo_Articulo = 21"
        BCombo Me, Combo1, "Articulos", "IDENTIFICACION", "CODIGO", 2, Format$(Fil), tArtic
        If Combo1.Tag <> "" Then
            'Me fijo si existe
            DimArt.Index = "Articulo"
            DimArt.Seek "=", Combo1.Tag
            If DimArt.NoMatch Then
                SetButtons True
                SetButtonsV True
                Image1.Visible = True
                cmdImp.Enabled = True
                cmdElim.Enabled = False
                cmdGuard.Enabled = True
            Else
                SetButtons True
                SetButtonsV True
                cmdImp.Enabled = True
                cmdElim.Enabled = True
                cmdGuard.Enabled = True
                TraerDatos
            End If
            SSTab1.Tab = 1
            Text1.SetFocus
        End If
    End If
End Sub

Private Sub Combo2_GotFocus()
    Foco Combo2
End Sub


Private Sub Combo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo2, "Unidades", "IdUnidad", "IdUnidad", 2, "", tUni
        If Combo2.Tag <> "" Then Text2.SetFocus
    End If
End Sub


Private Sub Combo2v_GotFocus()
    Foco Combo2v
End Sub


Private Sub Combo2v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo2v, "Unidades", "IdUnidad", "IdUnidad", 2, "", tUni
        If Combo2v.Tag <> "" Then Text2v.SetFocus
    End If
End Sub


Private Sub Combo3_GotFocus()
    Foco Combo3
End Sub


Private Sub Combo3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo3, "Unidades", "IdUnidad", "IdUnidad", 2, "", tUni
        If Combo3.Tag <> "" Then Text3.SetFocus
    End If
End Sub


Private Sub Combo3v_GotFocus()
    Foco Combo3v
End Sub


Private Sub Combo3v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo3v, "Unidades", "IdUnidad", "IdUnidad", 2, "", tUni
        If Combo3v.Tag <> "" Then Text3v.SetFocus
    End If
End Sub


Private Sub Combo4_GotFocus()
    Foco Combo4
End Sub


Private Sub Combo4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo4, "Unidades", "IdUnidad", "IdUnidad", 2, "", tUni
        If Combo4.Tag <> "" Then Text4.SetFocus
    End If
End Sub


Private Sub Combo4v_GotFocus()
    Foco Combo4v
End Sub


Private Sub Combo4v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo4v, "Unidades", "IdUnidad", "IdUnidad", 2, "", tUni
        If Combo4v.Tag <> "" Then Text4v.SetFocus
    End If
End Sub


Private Sub Combo5_GotFocus()
    Foco Combo5
End Sub


Private Sub Combo5_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo5, "Unidades", "IdUnidad", "IdUnidad", 2, "", tUni
        If Combo5.Tag <> "" Then Text7.SetFocus
    End If
End Sub


Private Sub Combo5v_GotFocus()
    Foco Combo5v
End Sub


Private Sub Combo5v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo5v, "Unidades", "IdUnidad", "IdUnidad", 2, "", tUni
        If Combo5v.Tag <> "" Then Text7v.SetFocus
    End If
End Sub


Private Sub Combo6_GotFocus()
    Foco Combo6
End Sub


Private Sub Combo6_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo6, "Unidades", "IdUnidad", "IdUnidad", 2, "", tUni
        If Combo6.Tag <> "" Then Text7.SetFocus
    End If
End Sub


Private Sub Combo6v_GotFocus()
    Foco Combo6v
End Sub


Private Sub Combo6v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo6v, "Unidades", "IdUnidad", "IdUnidad", 2, "", tUni
        If Combo6v.Tag <> "" Then Text7v.SetFocus
    End If
End Sub


Private Sub Combo7_GotFocus()
    Foco Combo7
End Sub


Private Sub Combo8_GotFocus()
    Foco Combo8
End Sub


Private Sub Combo8_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo8, "Materiales", "Descripcion", "CODIGO", 2, "", tMat
        If Combo8.Tag <> "" Then
        
            Set p = DB.OpenRecordset("Select Formula_Costo_DT10, IDUNIDAD, PCIO_COSTO from MATERIALES where Codigo = " & Combo8.Tag)
            If p.RecordCount > 0 Then
                If Not IsNull(p("Formula_Costo_DT10")) Then StatusBar1.SimpleText = p("Formula_Costo_DT10")
                If Not IsNull(p("IdUnidad")) Then Combo9.Text = p("IdUnidad")
                If Not esMO Then If p("Pcio_Costo") <> "" Then Text13 = p("Pcio_Costo")
            End If
            Set p = Nothing
            Text17.SetFocus
        End If
    End If
End Sub

Private Sub Combo8v_GotFocus()
    Foco Combo8v
End Sub


Private Sub Combo8v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo8v, "Materiales", "Descripcion", "CODIGO", 2, "", tMat
        If Combo8v.Tag <> "" Then
        
            Set p = DB.OpenRecordset("Select Formula_Costo_DT10, IDUNIDAD, PCIO_COSTO from MATERIALES where Codigo = " & Combo8v.Tag)
            If p.RecordCount > 0 Then
                If Not IsNull(p("Formula_Costo_DT10")) Then StatusBar1.SimpleText = p("Formula_Costo_DT10")
                If Not IsNull(p("IdUnidad")) Then Combo9v.Text = p("IdUnidad")
                If Not esMOv Then If p("Pcio_Costo") <> "" Then Text13v = p("Pcio_Costo")
            End If
            Set p = Nothing
            Text17v.SetFocus
        End If
    End If
End Sub


Private Sub Combo9_GotFocus()
    Foco Combo9
End Sub

Private Sub Combo9_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo9, "Unidades", "IdUnidad", "IdUnidad", 2, "", tUni
        If Combo9.Tag <> "" Then Text13.SetFocus
    End If
End Sub


Private Sub Combo9v_GotFocus()
    Foco Combo9v
End Sub


Private Sub Combo9v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo9v, "Unidades", "IdUnidad", "IdUnidad", 2, "", tUni
        If Combo9v.Tag <> "" Then Text13v.SetFocus
    End If
End Sub


Private Sub DBGrid1_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
'    LeoDatosM ByVal RowBuf, StartLocation, ByVal ReadPriorRows, Matriz, ByVal mFils
    Dim rowsFetched%
    rowsFetched% = 0
    Dim incr%
    If ReadPriorRows Then
        incr% = -1      ' Reading data backward
    Else
        incr% = 1       ' Reading data forward
    End If
    ' If StartLocation is NULL, then data is requested either from the first row or the last row.
    Dim curRow%
    If IsNull(StartLocation) Then
        If ReadPriorRows Then
           curRow% = mFils - 1     ' Reading data from the last row
        Else
           curRow% = 0           ' Reading data from the first row
        End If
    Else
        ' Reading data starting from the row next (previous) to StartLocation
        curRow% = Val(StartLocation) + incr%
    End If

    Dim i%
    i% = 0

    While i% < RowBuf.RowCount
        If curRow% < 0 Or curRow% >= mFils Then
            ' No more data to read, return RowCount and exit.
            RowBuf.RowCount = rowsFetched%
            Exit Sub
        End If
        For Col% = 0 To UBound(Matriz, 1)
            'Lo paso a string porque no se por qué da error en algunos casos
            If Not IsNull(Matriz(Col%, curRow%)) Then RowBuf.Value(i%, Col%) = CStr(Matriz(Col%, curRow%))
        Next Col%
        RowBuf.Bookmark(i%) = curRow%
        curRow% = curRow% + incr%
        rowsFetched% = rowsFetched% + 1
        i% = i% + 1
    Wend
    ' Return the number of rows of data fetched
    RowBuf.RowCount = rowsFetched%
End Sub


Private Sub DBGridV_UnboundGetRelativeBookmark(StartLocation As Variant, ByVal OffSet As Long, NewLocation As Variant, ApproximatePosition As Long)
    ' DBGrid1 calls this routine each time it needs to position a row.
    ' StartLocation is a bookmark supplied by the grid to indicate which records the grid wants to positioning from.
    ' If StartLocation is NULL, then data is requested either from the first row or the last row.

    If IsNull(StartLocation) Then
        If OffSet < 0 Then
            curRow% = OffSet + MaxRow ' Reading data from the last row
        Else
            curRow% = OffSet - 1      ' Reading data from the first row
        End If
    Else
        ' Positioning from StartLocation plus the OffSet
        curRow% = Val(StartLocation) + OffSet
    End If

    If curRow% < 0 Or curRow% >= MaxRow Then
        NewLocation = Null
    Else
        NewLocation = curRow%
        ApproximatePosition = curRow% + 1  ' One based
    End If
End Sub

Private Sub DBGridV_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
'    LeoDatosM ByVal RowBuf, StartLocation, ByVal ReadPriorRows, MatrizV, ByVal mFilsV
    Dim rowsFetched%
    rowsFetched% = 0
    Dim incr%
    If ReadPriorRows Then
        incr% = -1      ' Reading data backward
    Else
        incr% = 1       ' Reading data forward
    End If
    ' If StartLocation is NULL, then data is requested either from the first row or the last row.
    Dim curRow%
    If IsNull(StartLocation) Then
        If ReadPriorRows Then
           curRow% = mFilsV - 1     ' Reading data from the last row
        Else
           curRow% = 0           ' Reading data from the first row
        End If
    Else
        ' Reading data starting from the row next (previous) to StartLocation
        curRow% = Val(StartLocation) + incr%
    End If

    Dim i%
    i% = 0

    While i% < RowBuf.RowCount
        If curRow% < 0 Or curRow% >= mFilsV Then
            ' No more data to read, return RowCount and exit.
            RowBuf.RowCount = rowsFetched%
            Exit Sub
        End If
        For Col% = 0 To UBound(MatrizV, 1)
            'Lo paso a string porque no se por qué da error en algunos casos
            If MatrizV(Col%, curRow%) <> "" Then RowBuf.Value(i%, Col%) = CStr(MatrizV(Col%, curRow%))
        Next Col%
        RowBuf.Bookmark(i%) = curRow%
        curRow% = curRow% + incr%
        rowsFetched% = rowsFetched% + 1
        i% = i% + 1
    Wend
    ' Return the number of rows of data fetched
    RowBuf.RowCount = rowsFetched%
End Sub


Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Consultar", vbCritical
        Unload Me
    End If
End Sub

Private Sub SetButtonsV(Estado)
    cmdAddV.Enabled = Estado
    cmdEditV.Enabled = Estado
    cmdDelV.Enabled = Estado
    cmdMOv.Enabled = Estado
    cmdRecalc.Enabled = Estado
    cmdBase.Enabled = Estado
End Sub
Private Sub SetButtons(Estado)
    cmdAdd.Enabled = Estado
    cmdEdit.Enabled = Estado
    cmdDel.Enabled = Estado
    cmdMO.Enabled = Estado
End Sub

Private Sub Form_Load()
    Set tArtic = DB.OpenRecordset("Articulos")
    Set DimArt = DB.OpenRecordset("Articulos_Dimensiones")
    Set InsArt = DB.OpenRecordset("Articulos_Insumos")
    Set InsArtV = DB.OpenRecordset("Articulos_Insumos_Ult")
    Set TotArt = DB.OpenRecordset("Articulos_Totales")
    Set tUni = DB.OpenRecordset("Unidades")
    Set tMat = DB.OpenRecordset("Materiales")
    
    Lleno tUni, Combo2, "IdUnidad": Lleno tUni, Combo2v, "IdUnidad"
    Lleno tUni, Combo3, "IdUnidad": Lleno tUni, Combo3v, "IdUnidad"
    Lleno tUni, Combo4, "IdUnidad": Lleno tUni, Combo4v, "IdUnidad"
    Lleno tUni, Combo5, "IdUnidad": Lleno tUni, Combo5v, "IdUnidad"
    Lleno tUni, Combo6, "IdUnidad": Lleno tUni, Combo6v, "IdUnidad"
    Lleno tUni, Combo9, "IdUnidad": Lleno tUni, Combo9v, "IdUnidad"
    
    Lleno tMat, Combo8, "Descripcion": Lleno tMat, Combo8v, "Descripcion"
    
    Limpiar
    SetButtons False
    SetButtonsV False
    SetFields False
    SetFieldsV False
    Permiso = qPermisos(ByVal gbNivel, "CST01")

End Sub


Private Sub BajarItem(F)
    If Matriz(1, F) <> "" Then Combo8.Text = Matriz(1, F)
    If Matriz(2, F) <> "" Then Text12 = Matriz(2, F)
    If Matriz(3, F) <> "" Then Combo9.Text = Matriz(3, F)
    If Matriz(4, F) <> "" Then Text13 = Matriz(4, F)
    If Matriz(5, F) <> "" Then Text14 = Matriz(5, F)
    If Matriz(6, F) <> "" Then Combo8.Tag = Matriz(6, F)
    If Matriz(7, F) <> "" Then Text17 = Matriz(7, F)
    If Matriz(8, F) <> "" Then Text16 = Matriz(8, F)
    If Matriz(9, F) <> "" Then StatusBar1.SimpleText = Matriz(9, F)
    If Matriz(10, F) <> "" Then
        If Matriz(10, F) = "S" Then
            esMO = True
        Else
            esMO = False
        End If
    End If
End Sub

Private Sub AgregarItem()
    If Op = "A" Then
        If mFils = -1 Then mFils = 0
        mFils = mFils + 1
        ReDim Preserve Matriz(mCols, mFils)
        
        Matriz(0, mFils - 1) = mFils
        Matriz(1, mFils - 1) = Combo8.Text
        Matriz(2, mFils - 1) = Text12
        Matriz(3, mFils - 1) = Combo9.Text
        Matriz(4, mFils - 1) = Text13
        Matriz(5, mFils - 1) = Text14
        Matriz(6, mFils - 1) = Combo8.Tag
        Matriz(7, mFils - 1) = Text17
        Matriz(8, mFils - 1) = Text16
        Matriz(9, mFils - 1) = StatusBar1.SimpleText
        If esMO Then
            Matriz(10, mFils - 1) = "S"
        Else
            Matriz(10, mFils - 1) = "N"
        End If
    Else
        Fila = Val(Text18) - 1
        
        Matriz(0, Fila) = Fila + 1
        Matriz(1, Fila) = Combo8.Text
        Matriz(2, Fila) = Text12
        Matriz(3, Fila) = Combo9.Text
        Matriz(4, Fila) = Text13
        Matriz(5, Fila) = Text14
        Matriz(6, Fila) = Combo8.Tag
        Matriz(7, Fila) = Text17
        Matriz(8, Fila) = Text16
        Matriz(9, Fila) = StatusBar1.SimpleText
        If esMO Then
            Matriz(10, Fila) = "S"
        Else
            Matriz(10, Fila) = "N"
        End If
    End If
    DBGrid1.Refresh
    If Text15 <> "" Then
        Text15 = CDbl(Text15) + CDbl(Text14)
    Else
        Text15 = CDbl(Text14)
    End If
End Sub
Private Sub ValidarItem()
    Valido Me, "Materiales", "Descripcion", Combo8.Text, "Codigo", Combo8
    If EncontroVal = 1 Then
        Combo8.Text = ""
        Combo8.Tag = ""
        Combo8.SetFocus
        Exit Sub
    End If
    If Text12 = "" Then
        EncontroVal = 1
        Text12.SetFocus
        Exit Sub
    Else
        If Not IsNumeric(Text12) Then
            EncontroVal = 12
            Text12 = ""
            Text12.SetFocus
            Exit Sub
        End If
    End If
    Valido Me, "Unidades", "IdUnidad", Combo9.Text, "IdUnidad", Combo9
    If EncontroVal = 1 Then
        Combo9.Text = ""
        Combo9.Tag = ""
        Combo9.SetFocus
        Exit Sub
    End If
    If Text13 = "" Then
        EncontroVal = 1
        Text13.SetFocus
        Exit Sub
    Else
        If Not IsNumeric(Text13) Then
            EncontroVal = 1
            Text13 = ""
            Text13.SetFocus
            Exit Sub
        End If
    End If
    If Text14 = "" Then
        EncontroVal = 1
        Text14.SetFocus
        Exit Sub
    End If
End Sub

Private Sub Text1_Change()
    If Text1 <> "" And Text3 <> "" Then
        Text8 = (Text1 * Text11) + Text3
    End If
End Sub

Private Sub Text1_GotFocus()
    Text1.SelStart = 0
    Text1.SelLength = Len(Text1)
End Sub


Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text1) Then
            Combo2.SetFocus
        Else
            Text1 = ""
        End If
    End If
End Sub


Private Sub Text10_GotFocus()
    Text10.SelStart = 0
    Text10.SelLength = Len(Text10)
End Sub

Private Sub Text10_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text10) Then
            If cmdAdd.Enabled = True Then cmdAdd.SetFocus
        Else
            Text10 = ""
        End If
    End If
End Sub


Private Sub Text10v_GotFocus()
    Text10v.SelStart = 0
    Text10v.SelLength = Len(Text10v)
End Sub

Private Sub Text10v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text10v) Then
            txtCP.SetFocus
        Else
            Text10v = ""
        End If
    End If
End Sub


Private Sub Text12_Change()
'   10/02/06
'    If Text12 <> "" And Text13 <> "" Then
'        Text12 = Round(Text12, 3)
'        Text14 = (Text12) * (Text13)
'    End If
End Sub

Private Sub Text12_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text12) Then
            Text12 = ADecimal(gbSepDec, Text12)
            Combo9.SetFocus
        Else
            Text12 = ""
        End If
    End If
End Sub


Private Sub Text12v_Change()
    If Text12v <> "" And Text13v <> "" Then
        Text12v = Round(Text12v, 3)
        Text14v = (Text12v) * (Text13v)
    End If
End Sub


Private Sub Text12v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text12v) Then
            Text12v = ADecimal(gbSepDec, Text12v)
            Combo9v.SetFocus
        Else
            Text12v = ""
        End If
    End If
End Sub


Private Sub Text13_Change()
    If Text12 <> "" And Text13 <> "" Then
        Text14 = CDbl(Text12) * CDbl(Text13)
    End If
End Sub

Private Sub Text13_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text13) Then
            Text13 = ADecimal(gbSepDec, Text13)
            '10/02/06
            If Text12 <> "" And Text13 <> "" Then
                Text14 = CDbl(Text12) * CDbl(Text13)
            End If
            
            If cmdSI.Enabled = True Then cmdSI.SetFocus
        Else
            Text13 = ""
        End If
    End If
End Sub


Private Sub Text13v_Change()
    If Text12v <> "" And Text13v <> "" Then
        Text14v = CDbl(Text12v) * CDbl(Text13v)
    End If
End Sub

Private Sub Text13v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text13v) Then
            Text13v = ADecimal(gbSepDec, Text13v)
            If cmdSIv.Enabled = True Then cmdSIv.SetFocus
        Else
            Text13v = ""
        End If
    End If
End Sub


Private Sub Text14_Change()
    If Text14 <> "" Then
        Text14 = Round(Text14, 3)
    End If
End Sub

Private Sub Text14v_Change()
    If Text14v <> "" Then
        Text14v = Round(Text14v, 3)
    End If
End Sub


Private Sub Text15_Change()
    If Text15 <> "" Then
        If Text19 <> "" Then
            Text20 = CDbl(Text15) * CDbl(Text19) / 100
        End If
        If Text25 <> "" Then
            Text21 = CDbl(Text15) * CDbl(Text25) / 100
        End If
        If Text27 <> "" Then
            Text26 = CDbl(Text15) * CDbl(Text27) / 100
        End If
        Text15 = Round(Text15, 3)
        Text22 = CDbl(Text15)
        If Text20 <> "" Then Text22 = CDbl(Text22) + CDbl(Text20)
        If Text21 <> "" Then Text22 = CDbl(Text22) + CDbl(Text21)
        If Text26 <> "" Then Text22 = CDbl(Text22) + CDbl(Text26)
    End If
End Sub

Private Sub Text15v_Change()
    If Text15v <> "" Then
        If Text19v <> "" Then
            Text20v = CDbl(Text15v) * CDbl(Text19v) / 100
        End If
        If Text25v <> "" Then
            Text21v = CDbl(Text15v) * CDbl(Text25v) / 100
        End If
        If Text27v <> "" Then
            Text26v = CDbl(Text15v) * CDbl(Text27v) / 100
        End If
        Text15v = Round(Text15v, 3)
        Text22v = CDbl(Text15v)
        If Text20v <> "" Then Text22v = CDbl(Text22v) + CDbl(Text20v)
        If Text21v <> "" Then Text22v = CDbl(Text22v) + CDbl(Text21v)
        If Text26v <> "" Then Text22v = CDbl(Text22v) + CDbl(Text26v)
    End If

End Sub


Private Sub Text16_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text16 <> "" Then If Not IsNumeric(Text16) Then Text16 = ""
        DesglosarFormula
        If Text12 = "" Then
            Text12.SetFocus
        Else
            Combo9.SetFocus
        End If
    End If
End Sub


Private Sub Text16v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text16v <> "" Then If Not IsNumeric(Text16v) Then Text16v = ""
        DesglosarFormulaV
        If Text12v = "" Then
            Text12v.SetFocus
        Else
            Combo9v.SetFocus
        End If
    End If
End Sub


Private Sub Text17_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text17 <> "" Then If Not IsNumeric(Text17) Then Text17 = ""
        Text16.SetFocus
    End If
End Sub


Private Sub Text17v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text17v <> "" Then If Not IsNumeric(Text17v) Then Text17v = ""
        Text16v.SetFocus
    End If
End Sub


Private Sub Text18_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text18 = "" Then Exit Sub
        If Not IsNumeric(Text18) Or Val(Text18) = 0 Or Val(Text18) > mFils Then
            Text18 = ""
            Exit Sub
        End If
        
        Fila = Val(Text18) - 1
        If Op = "B" Then
            R = MsgBox("¿Confirma la eliminación de " & Matriz(1, Fila) & "?", 36)
            If R = 6 Then
                Text15 = CDbl(Text15) - CDbl(Matriz(5, Fila))
                BorroFilaM DBGrid1, ByVal Fila, Matriz, mFils, mCols
                DBGrid1.Refresh
                Renumerar
            End If
            LimpiarItem
            Text18 = ""
            If cmdAdd.Enabled = True Then cmdAdd.SetFocus
        Else
            SetFields True
            BajarItem (Fila)
            Text15 = CDbl(Text15) - CDbl(Matriz(5, Fila))
            Combo8.SetFocus
        End If
        Frame2.Visible = False
    End If
End Sub


Private Sub Text18v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text18v = "" Then Exit Sub
        If Not IsNumeric(Text18v) Or Val(Text18v) = 0 Or Val(Text18v) > mFilsV Then
            Text18v = ""
            Exit Sub
        End If
        
        FilaV = Val(Text18v) - 1
        If OpV = "B" Then
            R = MsgBox("¿Confirma la eliminación de " & MatrizV(1, FilaV) & "?", 36)
            If R = 6 Then
                Text15v = CDbl(Text15v) - CDbl(MatrizV(5, FilaV))
                BorroFilaM DBGridV, ByVal FilaV, MatrizV, mFilsV, mColsV
                DBGridV.Refresh
                RenumerarV
            End If
            LimpiarItemV
            Text18v = ""
            If cmdAddV.Enabled = True Then cmdAddV.SetFocus
        Else
            SetFieldsV True
            BajarItemV (FilaV)
            If Text15v <> "" Then Text15v = CDbl(Text15v) - CDbl(MatrizV(5, FilaV))
            Combo8v.SetFocus
        End If
        Frame2v.Visible = False
    End If
End Sub


Private Sub Text19_Change()
    If Text19 <> "" And Text15 <> "" Then
        Text20 = CDbl(Text15) * CDbl(Text19) / 100
        Text22 = CDbl(Text15)
        If Text20 <> "" Then Text22 = CDbl(Text22) + CDbl(Text20)
        If Text21 <> "" Then Text22 = CDbl(Text22) + CDbl(Text21)
        If Text26 <> "" Then Text22 = CDbl(Text22) + CDbl(Text26)
    End If
End Sub

Private Sub Text19_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text19 = ADecimal(gbSepDec, Text19)
    End If
End Sub


Private Sub Text19v_Change()
    If Text19v <> "" And Text15v <> "" Then
        Text20v = CDbl(Text15v) * CDbl(Text19v) / 100
        Text22v = CDbl(Text15v)
        If Text20v <> "" Then Text22v = CDbl(Text22v) + CDbl(Text20v)
        If Text21v <> "" Then Text22v = CDbl(Text22v) + CDbl(Text21v)
        If Text26v <> "" Then Text22v = CDbl(Text22v) + CDbl(Text26v)
    End If
End Sub

Private Sub Text19v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text19v = ADecimal(gbSepDec, Text19v)
    End If
End Sub


Private Sub Text1v_Change()
    If Text1v <> "" And Text3v <> "" Then
        Text8v = (Text1v * Text11v) + Text3v
    End If
End Sub

Private Sub Text1v_GotFocus()
    Text1v.SelStart = 0
    Text1v.SelLength = Len(Text1v)
End Sub


Private Sub Text1v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text1v) Then
            Text1v = ADecimal(gbSepDec, Text1v)
            Combo2v.SetFocus
        Else
            Text1v = ""
        End If
    End If
End Sub


Private Sub Text2_GotFocus()
    Text2.SelStart = 0
    Text2.SelLength = Len(Text2)
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text2) Then
            Combo3.SetFocus
        Else
            Text2 = ""
        End If
    End If
End Sub


Private Sub Text20_Change()
    If Text20 <> "" Then Text20 = Round(Text20, 3)
End Sub

Private Sub Text20v_Change()
    If Text20v <> "" Then Text20v = Round(Text20v, 3)
End Sub

Private Sub Text21_Change()
    If Text21 <> "" Then Text21 = Round(Text21, 3)
End Sub

Private Sub Text21v_Change()
    If Text21v <> "" Then Text21v = Round(Text21v, 3)
End Sub


Private Sub Text22_Change()
    If Text22 <> "" Then
        Text22 = Round(Text22, 3)
        If Text29 <> "" Then
            Text28 = Text22 * Text29 / 100
        End If
        If Text31 <> "" Then
            Text30 = Text22 * Text31 / 100
        End If
        Text23 = CDbl(Text22) + CDbl(Text28) + CDbl(Text30)
        If Text24 <> "" Then
            Text32 = Text23 + Text24
        Else
            Text32 = Text23
        End If
    End If
End Sub

Private Sub Text22v_Change()
    If Text22v <> "" Then
        Text22v = Round(Text22v, 3)
        If Text29v <> "" Then
            Text28v = Text22v * Text29v / 100
        End If
        If Text31v <> "" Then
            Text30v = Text22v * Text31v / 100
        End If
        '0908
        If Text22v <> "" Then Text23v = CDbl(Text22v)
        If Text28v <> "" Then Text23v = CDbl(Text23v) + CDbl(Text28v)
        If Text30v <> "" Then Text23v = CDbl(Text23v) + CDbl(Text30v)
        'Text23v = CDbl(Text22v) + CDbl(Text28v) + CDbl(Text30v)
        If Text24v <> "" Then
            Text32v = Text23v + Text24v
        Else
            Text32v = Text23v
        End If
    End If

End Sub


Private Sub Text23_Change()
    If Text23 <> "" Then Text23 = Round(Text23, 3)
    If Text24 <> "" Then
        If IsNumeric(Text23) And IsNumeric(Text24) Then Text32 = CDbl(Text23) + CDbl(Text24)
    Else
        Text32 = Text23
    End If
End Sub

Private Sub Text23v_Change()
    If Text23v <> "" Then Text23v = Round(Text23v, 3)
    If Text24v <> "" Then
        If IsNumeric(Text23v) And IsNumeric(Text24v) Then Text32v = CDbl(Text23v) + CDbl(Text24v)
    Else
        Text32v = Text23v
    End If
End Sub

Private Sub Text24_Change()
    If Text24 <> "" And Text23 <> "" Then
        Text32 = CDbl(Text23) + CDbl(Text24)
    End If
End Sub

Private Sub Text24v_Change()
    If Text24v <> "" And Text23v <> "" Then
        Text32v = CDbl(Text23v) + CDbl(Text24v)
    End If
End Sub


Private Sub Text25_Change()
    If Text25 <> "" And Text15 <> "" Then
        Text21 = CDbl(Text15) * CDbl(Text25) / 100
        Text22 = CDbl(Text15)
        If Text20 <> "" Then Text22 = CDbl(Text22) + CDbl(Text20)
        If Text21 <> "" Then Text22 = CDbl(Text22) + CDbl(Text21)
        If Text26 <> "" Then Text22 = CDbl(Text22) + CDbl(Text26)
    End If
End Sub

Private Sub Text25_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text25 = ADecimal(gbSepDec, Text25)
    End If
End Sub


Private Sub Text25v_Change()
    If Text25v <> "" And Text15v <> "" Then
        Text21v = CDbl(Text15v) * CDbl(Text25v) / 100
        Text22v = CDbl(Text15v)
        If Text20v <> "" Then Text22v = CDbl(Text22v) + CDbl(Text20v)
        If Text21v <> "" Then Text22v = CDbl(Text22v) + CDbl(Text21v)
        If Text26v <> "" Then Text22v = CDbl(Text22v) + CDbl(Text26v)
    End If
End Sub

Private Sub Text25v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text25v = ADecimal(gbSepDec, Text25v)
    End If
End Sub


Private Sub Text26_Change()
    If Text26 <> "" Then Text26 = Round(Text26, 3)
End Sub

Private Sub Text26v_Change()
    If Text26v <> "" Then Text26v = Round(Text26v, 3)
End Sub

Private Sub Text27_Change()
    If Text27 <> "" And Text15 <> "" Then
        Text26 = CDbl(Text15) * CDbl(Text27) / 100
        Text22 = CDbl(Text15)
        If Text20 <> "" Then Text22 = CDbl(Text22) + CDbl(Text20)
        If Text21 <> "" Then Text22 = CDbl(Text22) + CDbl(Text21)
        If Text26 <> "" Then Text22 = CDbl(Text22) + CDbl(Text26)
    End If
End Sub

Private Sub Text27_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text27 = ADecimal(gbSepDec, Text27)
    End If
End Sub


Private Sub Text27v_Change()
    If Text27v <> "" And Text15v <> "" Then
        Text26v = CDbl(Text15v) * CDbl(Text27v) / 100
        Text22v = CDbl(Text15v)
        If Text20v <> "" Then Text22v = CDbl(Text22v) + CDbl(Text20v)
        If Text21v <> "" Then Text22v = CDbl(Text22v) + CDbl(Text21v)
        If Text26v <> "" Then Text22v = CDbl(Text22v) + CDbl(Text26v)
    End If
End Sub

Private Sub Text27v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text27v = ADecimal(gbSepDec, Text27v)
    End If
End Sub


Private Sub Text28_Change()
    If Text28 <> "" Then Text28 = Round(Text28, 3)
End Sub

Private Sub Text28v_Change()
    If Text28v <> "" Then Text28v = Round(Text28v, 3)
End Sub

Private Sub Text29_Change()
    If Text29 <> "" And Text22 <> "" Then
        Text28 = CDbl(Text22) * CDbl(Text29) / 100
        Text23 = CDbl(Text22)
        If Text28 <> "" Then Text23 = CDbl(Text23) + CDbl(Text28)
        If Text30 <> "" Then Text23 = CDbl(Text23) + CDbl(Text30)
    End If
End Sub


Private Sub Text29_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text29 = ADecimal(gbSepDec, Text29)
    End If
End Sub


Private Sub Text29v_Change()
    If Text29v <> "" And Text22v <> "" Then
        Text28v = CDbl(Text22v) * CDbl(Text29v) / 100
        Text23v = CDbl(Text22v)
        If Text28v <> "" Then Text23v = CDbl(Text23v) + CDbl(Text28v)
        If Text30v <> "" Then Text23v = CDbl(Text23v) + CDbl(Text30v)
    End If
End Sub

Private Sub Text29v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text29v = ADecimal(gbSepDec, Text29v)
    End If
End Sub


Private Sub Text2v_GotFocus()
    Text2v.SelStart = 0
    Text2v.SelLength = Len(Text2v)
End Sub

Private Sub Text2v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text2v) Then
            Combo3v.SetFocus
        Else
            Text2v = ""
        End If
    End If
End Sub


Private Sub Text3_Change()
    If Text1 <> "" And Text3 <> "" Then
        Text8 = CDbl(Text1) * CDbl(Text11) + CDbl(Text3)
    End If
End Sub

Private Sub Text3_GotFocus()
    Text3.SelStart = 0
    Text3.SelLength = Len(Text3)
End Sub


Private Sub Text3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text3) Then
            Combo4.SetFocus
        Else
            Text3 = ""
        End If
    End If
End Sub


Private Sub Text30_Change()
    If Text30 <> "" Then Text30 = Round(Text30, 3)
End Sub

Private Sub Text30v_Change()
    If Text30v <> "" Then Text30v = Round(Text30v, 3)
End Sub

Private Sub Text31_Change()
    If Text31 <> "" And Text22 <> "" Then
        Text30 = CDbl(Text22) * CDbl(Text31) / 100
        Text23 = CDbl(Text22)
        If Text28 <> "" Then Text23 = CDbl(Text23) + CDbl(Text28)
        If Text30 <> "" Then Text23 = CDbl(Text23) + CDbl(Text30)
    End If
End Sub

Private Sub Text31_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text31 = ADecimal(gbSepDec, Text31)
    End If
End Sub


Private Sub Text31v_Change()
    If Text31v <> "" And Text22v <> "" Then
        Text30v = CDbl(Text22v) * CDbl(Text31v) / 100
        Text23v = CDbl(Text22v)
        If Text28v <> "" Then Text23v = CDbl(Text23v) + CDbl(Text28v)
        If Text30v <> "" Then Text23v = CDbl(Text23v) + CDbl(Text30v)
    End If
End Sub

Private Sub Text31v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text31v = ADecimal(gbSepDec, Text31v)
    End If
End Sub


Private Sub Text32_Change()
    If Text32 <> "" Then Text32 = Round(Text32, 3)
End Sub

Private Sub Text32v_Change()
    If Text32v <> "" Then Text32v = Round(Text32v, 3)
End Sub

Private Sub Text3v_Change()
    If Text1v <> "" And Text3v <> "" Then
        Text8v = (Text1v * Text11v) + Text3v
    End If
End Sub

Private Sub Text3v_GotFocus()
    Text3v.SelStart = 0
    Text3v.SelLength = Len(Text3v)
End Sub


Private Sub Text3v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text3v) Then
            Combo4v.SetFocus
        Else
            Text3v = ""
        End If
    End If
End Sub


Private Sub Text4_Change()
    If Text4 <> "" And Text6 <> "" Then
        If IsNumeric(Text4) And IsNumeric(Text6) Then
            Text5 = (Text4) * (Text6)
        End If
    End If
End Sub

Private Sub Text4_GotFocus()
    Text4.SelStart = 0
    Text4.SelLength = Len(Text4)
End Sub


Private Sub Text4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text4) Then
            Text4 = ADecimal(gbSepDec, Text4)
            Combo5.SetFocus
        Else
            Text4 = ""
        End If
    End If
End Sub


Private Sub Text4v_Change()
    If Text4v <> "" And Text6v <> "" Then
        If IsNumeric(Text4v) And IsNumeric(Text6v) Then
            Text5v = (Text4v) * (Text6v)
        End If
    End If
End Sub

Private Sub Text4v_GotFocus()
    Text4v.SelStart = 0
    Text4v.SelLength = Len(Text4v)
End Sub


Private Sub Text4v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text4v) Then
            Text4v = ADecimal(gbSepDec, Text4v)
            Combo5v.SetFocus
        Else
            Text4v = ""
        End If
    End If
End Sub


Private Sub Text5_GotFocus()
    Text5.SelStart = 0
    Text5.SelLength = Len(Text5)
End Sub

Private Sub Text5_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text5) Then
            Combo6.SetFocus
        Else
            Text5 = ""
        End If
    End If
End Sub


Private Sub Text5v_GotFocus()
    Text5v.SelStart = 0
    Text5v.SelLength = Len(Text5v)
End Sub

Private Sub Text5v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text5v) Then
            Combo6v.SetFocus
        Else
            Text5v = ""
        End If
    End If
End Sub


Private Sub Text6_Change()
    If Text4 <> "" And Text6 <> "" Then
        Text5 = CDbl(Text4) * CDbl(Text6)
    End If
End Sub

Private Sub Text6_GotFocus()
    Text6.SelStart = 0
    Text6.SelLength = Len(Text6)
End Sub


Private Sub Text6_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text6) Then
            Text7.SetFocus
        Else
            Text6 = ""
        End If
    End If
End Sub


Private Sub Text6v_Change()
    If Text4v <> "" And Text6v <> "" Then
        Text5v = CDbl(Text4v) * CDbl(Text6v)
    End If
End Sub

Private Sub Text6v_GotFocus()
    Text6v.SelStart = 0
    Text6v.SelLength = Len(Text6v)
End Sub


Private Sub Text6v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text6v) Then
            Text7v.SetFocus
        Else
            Text6v = ""
        End If
    End If
End Sub


Private Sub Text7_GotFocus()
    Text7.SelStart = 0
    Text7.SelLength = Len(Text7)
End Sub

Private Sub Text7_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text7) Then
            Text9.SetFocus
        Else
            Text7 = ""
        End If
    End If
End Sub




Private Sub Text7v_GotFocus()
    Text7v.SelStart = 0
    Text7v.SelLength = Len(Text7v)
End Sub

Private Sub Text7v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text7v) Then
            Text9v.SetFocus
        Else
            Text7v = ""
        End If
    End If
End Sub


Private Sub Text9_GotFocus()
    Text9.SelStart = 0
    Text9.SelLength = Len(Text9)
End Sub

Private Sub Text9_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text9) Then
            Text9 = ADecimal(gbSepDec, Text9)
            Text10.SetFocus
        Else
            Text9 = ""
        End If
    End If
End Sub


Private Sub Text9v_GotFocus()
    Text9v.SelStart = 0
    Text9v.SelLength = Len(Text9v)
End Sub

Private Sub Text9v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text9v) Then
            Text9v = ADecimal(gbSepDec, Text9v)
            Text10v.SetFocus
        Else
            Text9v = ""
        End If
    End If
End Sub


Private Sub txtCP_Change()
'    cmdRecalc.SetFocus
End Sub


Private Sub txtCP_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If txtCP = "" Then txtCP = 1
        If Not IsNumeric(txtCP) Then txtCP = 1
        If cmdAddV.Enabled = True Then cmdAddV.SetFocus
    End If
End Sub


