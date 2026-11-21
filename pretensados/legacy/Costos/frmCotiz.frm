VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form frmCotiz 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cotizaciones"
   ClientHeight    =   7890
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9225
   Icon            =   "frmCotiz.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7890
   ScaleWidth      =   9225
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox Text20 
      Alignment       =   2  'Center
      ForeColor       =   &H000000C0&
      Height          =   285
      Left            =   7680
      Locked          =   -1  'True
      TabIndex        =   67
      Text            =   "Text20"
      Top             =   6840
      Width           =   1455
   End
   Begin VB.TextBox Text28 
      Alignment       =   2  'Center
      ForeColor       =   &H00404040&
      Height          =   285
      Left            =   7680
      Locked          =   -1  'True
      TabIndex        =   66
      Text            =   "Text28"
      Top             =   6600
      Width           =   1455
   End
   Begin VB.TextBox Text27 
      Alignment       =   2  'Center
      ForeColor       =   &H00404040&
      Height          =   285
      Left            =   7140
      TabIndex        =   65
      Text            =   "Text27"
      Top             =   6600
      Width           =   495
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Imprimir % rentabilidad"
      Height          =   495
      Left            =   3000
      TabIndex        =   80
      Top             =   6240
      Width           =   1335
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   480
      Top             =   4320
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
      WindowShowRefreshBtn=   -1  'True
   End
   Begin VB.TextBox Text24 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   6480
      TabIndex        =   75
      Text            =   "Text24"
      ToolTipText     =   "Porcentaje sobre el costo"
      Top             =   7560
      Width           =   1215
   End
   Begin VB.TextBox Text23 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   2760
      Locked          =   -1  'True
      TabIndex        =   73
      Text            =   "Text23"
      ToolTipText     =   "Porcentaje sobre el costo"
      Top             =   7560
      Width           =   975
   End
   Begin VB.TextBox Text21 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   960
      TabIndex        =   71
      Text            =   "Text21"
      ToolTipText     =   "Porcentaje sobre el costo"
      Top             =   7560
      Width           =   855
   End
   Begin VB.TextBox Text18 
      Alignment       =   2  'Center
      ForeColor       =   &H00404040&
      Height          =   285
      Left            =   7140
      TabIndex        =   63
      Text            =   "Text18"
      Top             =   6360
      Width           =   495
   End
   Begin VB.TextBox Text19 
      Alignment       =   2  'Center
      ForeColor       =   &H00404040&
      Height          =   285
      Left            =   7680
      Locked          =   -1  'True
      TabIndex        =   64
      Text            =   "Text19"
      Top             =   6360
      Width           =   1455
   End
   Begin MSDBGrid.DBGrid DBGrid1 
      Height          =   3255
      Left            =   120
      OleObjectBlob   =   "frmCotiz.frx":1CFA
      TabIndex        =   23
      Top             =   2880
      Width           =   9015
   End
   Begin VB.TextBox Text16 
      Alignment       =   2  'Center
      ForeColor       =   &H00C00000&
      Height          =   285
      Left            =   5160
      TabIndex        =   60
      Text            =   "Text16"
      Top             =   6360
      Width           =   1215
   End
   Begin VB.TextBox Text17 
      Alignment       =   2  'Center
      ForeColor       =   &H00008000&
      Height          =   285
      Left            =   7680
      Locked          =   -1  'True
      TabIndex        =   62
      Text            =   "Text17"
      Top             =   6120
      Width           =   1455
   End
   Begin VB.CommandButton cmdNO 
      Height          =   375
      Left            =   8160
      Picture         =   "frmCotiz.frx":322C
      Style           =   1  'Graphical
      TabIndex        =   33
      ToolTipText     =   "Cancelar ítem"
      Top             =   7440
      Width           =   375
   End
   Begin VB.TextBox Text15 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   4680
      TabIndex        =   31
      Text            =   "Text15"
      ToolTipText     =   "Porcentaje sobre el costo"
      Top             =   7560
      Width           =   855
   End
   Begin VB.TextBox Text14 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   6480
      TabIndex        =   30
      Text            =   "Text14"
      ToolTipText     =   "Porcentaje sobre el costo"
      Top             =   7200
      Width           =   1215
   End
   Begin VB.TextBox Text13 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   4680
      TabIndex        =   29
      Text            =   "Text13"
      ToolTipText     =   "Porcentaje sobre el costo"
      Top             =   7200
      Width           =   855
   End
   Begin VB.CommandButton cmdSI 
      Height          =   375
      Left            =   7800
      Picture         =   "frmCotiz.frx":3536
      Style           =   1  'Graphical
      TabIndex        =   32
      ToolTipText     =   "Aceptar ítem"
      Top             =   7440
      Width           =   375
   End
   Begin VB.ComboBox Combo5 
      Height          =   315
      Left            =   240
      Sorted          =   -1  'True
      TabIndex        =   28
      Text            =   "Combo5"
      Top             =   7200
      Width           =   3495
   End
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   1680
      TabIndex        =   52
      Top             =   6360
      Visible         =   0   'False
      Width           =   855
      Begin VB.TextBox Text22 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   240
         TabIndex        =   27
         Text            =   "Text18"
         Top             =   0
         Width           =   495
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         Caption         =   "#"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   0
         TabIndex        =   53
         Top             =   0
         Width           =   105
      End
   End
   Begin VB.CommandButton cmdDel 
      Height          =   375
      Left            =   1200
      Picture         =   "frmCotiz.frx":3840
      Style           =   1  'Graphical
      TabIndex        =   26
      ToolTipText     =   "Borrar ítem"
      Top             =   6240
      Width           =   375
   End
   Begin VB.CommandButton cmdEdit 
      Height          =   375
      Left            =   720
      Picture         =   "frmCotiz.frx":4402
      Style           =   1  'Graphical
      TabIndex        =   25
      ToolTipText     =   "Modificar ítem"
      Top             =   6240
      Width           =   375
   End
   Begin VB.CommandButton cmdAdd 
      Height          =   375
      Left            =   240
      Picture         =   "frmCotiz.frx":4FC4
      Style           =   1  'Graphical
      TabIndex        =   24
      ToolTipText     =   "Agregar ítem"
      Top             =   6240
      Width           =   375
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   1815
      Left            =   120
      TabIndex        =   38
      Top             =   960
      Width           =   9015
      _ExtentX        =   15901
      _ExtentY        =   3201
      _Version        =   393216
      Style           =   1
      Tabs            =   2
      Tab             =   1
      TabHeight       =   520
      TabCaption(0)   =   "Datos del Cliente"
      TabPicture(0)   =   "frmCotiz.frx":5B86
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "Label16"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label15"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label13"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label12"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Label11"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Label10"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Label2"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Label31"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Text11"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "Text10"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "Combo1"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "Text9"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "Text8"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "Text25"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "Text7"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "Text6"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).ControlCount=   16
      TabCaption(1)   =   "Condiciones Generales"
      TabPicture(1)   =   "frmCotiz.frx":5BA2
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "Label9"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "Label8"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "Label6"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "Label5"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).Control(4)=   "Label7"
      Tab(1).Control(4).Enabled=   0   'False
      Tab(1).Control(5)=   "Label4"
      Tab(1).Control(5).Enabled=   0   'False
      Tab(1).Control(6)=   "Combo4"
      Tab(1).Control(6).Enabled=   0   'False
      Tab(1).Control(7)=   "Text5"
      Tab(1).Control(7).Enabled=   0   'False
      Tab(1).Control(8)=   "Text4"
      Tab(1).Control(8).Enabled=   0   'False
      Tab(1).Control(9)=   "Combo3"
      Tab(1).Control(9).Enabled=   0   'False
      Tab(1).Control(10)=   "Text3"
      Tab(1).Control(10).Enabled=   0   'False
      Tab(1).Control(11)=   "Combo2"
      Tab(1).Control(11).Enabled=   0   'False
      Tab(1).Control(12)=   "Text26"
      Tab(1).Control(12).Enabled=   0   'False
      Tab(1).ControlCount=   13
      Begin VB.TextBox Text26 
         Height          =   285
         Left            =   1320
         MaxLength       =   100
         TabIndex        =   79
         Text            =   "Text26"
         Top             =   1560
         Width           =   3255
      End
      Begin VB.TextBox Text6 
         Height          =   285
         Left            =   -73920
         Locked          =   -1  'True
         TabIndex        =   11
         Text            =   "Text6"
         Top             =   840
         Width           =   3255
      End
      Begin VB.TextBox Text7 
         Height          =   285
         Left            =   -73920
         Locked          =   -1  'True
         TabIndex        =   13
         Text            =   "Text7"
         Top             =   1080
         Width           =   3255
      End
      Begin VB.TextBox Text25 
         Height          =   285
         Left            =   -73920
         Locked          =   -1  'True
         TabIndex        =   77
         Text            =   "Text25"
         Top             =   1320
         Width           =   1215
      End
      Begin VB.TextBox Text8 
         Height          =   285
         Left            =   -69600
         Locked          =   -1  'True
         TabIndex        =   12
         Text            =   "Text8"
         Top             =   840
         Width           =   3255
      End
      Begin VB.TextBox Text9 
         Height          =   285
         Left            =   -69600
         Locked          =   -1  'True
         TabIndex        =   14
         Text            =   "Text9"
         Top             =   1080
         Width           =   3255
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Left            =   1320
         Sorted          =   -1  'True
         TabIndex        =   17
         Text            =   "Combo2"
         ToolTipText     =   "Plazo de entrega"
         Top             =   480
         Width           =   3255
      End
      Begin VB.TextBox Text3 
         Height          =   285
         Left            =   5400
         MaxLength       =   100
         TabIndex        =   18
         Text            =   "Text3"
         ToolTipText     =   "Lugar de entrega"
         Top             =   480
         Width           =   3255
      End
      Begin VB.ComboBox Combo3 
         Height          =   315
         Left            =   1320
         Sorted          =   -1  'True
         TabIndex        =   21
         Text            =   "Combo3"
         Top             =   1200
         Width           =   3255
      End
      Begin VB.TextBox Text4 
         Height          =   285
         Left            =   1320
         MaxLength       =   100
         TabIndex        =   19
         Text            =   "Text4"
         Top             =   840
         Width           =   3255
      End
      Begin VB.TextBox Text5 
         Height          =   285
         Left            =   5400
         MaxLength       =   100
         TabIndex        =   20
         Text            =   "Text5"
         Top             =   840
         Width           =   3255
      End
      Begin VB.ComboBox Combo4 
         Height          =   315
         Left            =   5400
         Sorted          =   -1  'True
         TabIndex        =   22
         Text            =   "Combo4"
         ToolTipText     =   "Validez de la oferta"
         Top             =   1200
         Width           =   3255
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Left            =   -73920
         Sorted          =   -1  'True
         TabIndex        =   10
         Text            =   "Combo1"
         Top             =   480
         Width           =   7575
      End
      Begin VB.TextBox Text10 
         Height          =   285
         Left            =   -72120
         Locked          =   -1  'True
         TabIndex        =   15
         Text            =   "Text10"
         Top             =   1320
         Width           =   1455
      End
      Begin VB.TextBox Text11 
         Height          =   285
         Left            =   -69600
         MaxLength       =   100
         TabIndex        =   16
         Text            =   "Text11"
         Top             =   1320
         Width           =   3255
      End
      Begin VB.Label Label31 
         AutoSize        =   -1  'True
         Caption         =   "Cód. Postal"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -74760
         TabIndex        =   78
         Top             =   1320
         Width           =   810
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Plazo entrega"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   240
         TabIndex        =   51
         ToolTipText     =   "Plazo de entrega"
         Top             =   480
         Width           =   975
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Lugar"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   4680
         TabIndex        =   50
         ToolTipText     =   "Lugar de entrega"
         Top             =   480
         Width           =   405
      End
      Begin VB.Label Label5 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Forma Pago"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   240
         TabIndex        =   49
         Top             =   1200
         Width           =   855
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Flete"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   240
         TabIndex        =   48
         Top             =   840
         Width           =   345
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Observ."
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   4680
         TabIndex        =   47
         Top             =   840
         Width           =   555
      End
      Begin VB.Label Label9 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Vigencia"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   4680
         TabIndex        =   46
         ToolTipText     =   "Validez de la oferta"
         Top             =   1200
         Width           =   615
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nombre"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -74760
         TabIndex        =   45
         Top             =   480
         Width           =   555
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Dirección"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -74760
         TabIndex        =   44
         Top             =   840
         Width           =   675
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Tel. /Fax"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -74760
         TabIndex        =   43
         Top             =   1080
         Width           =   645
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "Localidad"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -70440
         TabIndex        =   42
         Top             =   840
         Width           =   690
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "e-Mail"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -70440
         TabIndex        =   41
         Top             =   1080
         Width           =   420
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         Caption         =   "CUIT"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -72600
         TabIndex        =   40
         Top             =   1380
         Width           =   375
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         Caption         =   "Contacto"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   -70440
         TabIndex        =   39
         Top             =   1320
         Width           =   645
      End
   End
   Begin VB.Frame Frame2 
      Height          =   855
      Left            =   120
      TabIndex        =   34
      Top             =   0
      Width           =   9015
      Begin VB.CommandButton cmdCons 
         Height          =   495
         Left            =   8280
         Picture         =   "frmCotiz.frx":5BBE
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Consultar"
         Top             =   240
         Width           =   615
      End
      Begin VB.CommandButton cmdNew 
         Height          =   495
         Left            =   7680
         Picture         =   "frmCotiz.frx":5EC8
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "Nueva versión"
         Top             =   240
         Width           =   615
      End
      Begin VB.TextBox Text12 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   3480
         TabIndex        =   3
         Text            =   "Text12"
         ToolTipText     =   "Porcentaje sobre el costo"
         Top             =   480
         Width           =   975
      End
      Begin VB.CommandButton cmdImp 
         Height          =   495
         Left            =   7080
         Picture         =   "frmCotiz.frx":6D0A
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Imprimir cotización"
         Top             =   240
         Width           =   615
      End
      Begin VB.CommandButton cmdElim 
         Height          =   495
         Left            =   6480
         Picture         =   "frmCotiz.frx":75D4
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "Borrar cotización"
         Top             =   240
         Width           =   615
      End
      Begin VB.CommandButton cmdCancel 
         Height          =   495
         Left            =   5880
         MaskColor       =   &H00FFFFFF&
         Picture         =   "frmCotiz.frx":78DE
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Cancelar las modificaciones"
         Top             =   240
         Width           =   615
      End
      Begin VB.CommandButton cmdGuard 
         Height          =   495
         Left            =   5280
         MaskColor       =   &H00FFFFFF&
         Picture         =   "frmCotiz.frx":7BE8
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "Guardar los cambios"
         Top             =   240
         Width           =   615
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
         Left            =   1560
         TabIndex        =   1
         Text            =   "Text2"
         Top             =   480
         Width           =   375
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
         Left            =   360
         TabIndex        =   0
         Text            =   "Text1"
         Top             =   480
         Width           =   855
      End
      Begin MSMask.MaskEdBox DateText1 
         Height          =   300
         Left            =   2160
         TabIndex        =   2
         Top             =   480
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
      Begin VB.Label Label23 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Versión"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   1440
         TabIndex        =   59
         Top             =   240
         Width           =   525
      End
      Begin VB.Label Label17 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "% s/Costo"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   3480
         TabIndex        =   54
         Top             =   240
         Width           =   720
      End
      Begin VB.Label Label3 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   2160
         TabIndex        =   37
         Top             =   240
         Width           =   450
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "/"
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
         Left            =   1320
         TabIndex        =   36
         Top             =   480
         Width           =   105
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         Caption         =   "Nº Cotización"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   360
         TabIndex        =   35
         Top             =   240
         Width           =   960
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   4680
         Picture         =   "frmCotiz.frx":802A
         Top             =   240
         Width           =   480
      End
   End
   Begin VB.Label Label27 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "T O T A L"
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
      Left            =   6480
      TabIndex        =   70
      Top             =   6840
      Width           =   1155
   End
   Begin VB.Label Label32 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "% IIBB"
      Height          =   285
      Left            =   6480
      TabIndex        =   81
      Top             =   6600
      Width           =   675
   End
   Begin VB.Label Label30 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Pcio. Total"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   5640
      TabIndex        =   76
      Top             =   7560
      Width           =   765
   End
   Begin VB.Label Label29 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Kgs. Total"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   1920
      TabIndex        =   74
      Top             =   7560
      Width           =   720
   End
   Begin VB.Label Label28 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Kgs. Unit."
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   240
      TabIndex        =   72
      Top             =   7560
      Width           =   690
   End
   Begin VB.Label Label26 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "% IVA"
      Height          =   285
      Left            =   6480
      TabIndex        =   69
      Top             =   6360
      Width           =   675
   End
   Begin VB.Label Label25 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Subtotal"
      Height          =   285
      Left            =   6480
      TabIndex        =   68
      Top             =   6120
      Width           =   1155
   End
   Begin VB.Label Label24 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Kgs."
      Height          =   285
      Left            =   4680
      TabIndex        =   61
      Top             =   6360
      Width           =   495
   End
   Begin VB.Label Label21 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Artículo"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   240
      TabIndex        =   57
      Top             =   6960
      Width           =   555
   End
   Begin VB.Label Label22 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Pcio. Unit."
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   3840
      TabIndex        =   58
      Top             =   7560
      Width           =   735
   End
   Begin VB.Label Label20 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "% s/Costo"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   5640
      TabIndex        =   56
      Top             =   7200
      Width           =   720
   End
   Begin VB.Label Label19 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Cantidad"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   3840
      TabIndex        =   55
      Top             =   7200
      Width           =   630
   End
End
Attribute VB_Name = "frmCotiz"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Permiso As String
Dim Op As String

Dim Cotiz As Recordset
Dim CotizIt As Recordset
Dim ContC As Recordset
Dim tArtic As Recordset
Dim tPlazos As Recordset
Dim tVigencias As Recordset
Dim tFPago As Recordset
Dim tCltes As Recordset
Dim tLocal As Recordset
Dim listA As Recordset
Dim LisIt As Recordset
Dim ArtDim As Recordset
Private Sub DatosClte()
    tCltes.Index = "Codigo"
    tCltes.Seek "=", Combo1.Tag
    If Not tCltes.NoMatch Then
        If tCltes("Direccion") <> "" Then Text6 = tCltes("Direccion")
        If tCltes("Telefono") <> "" Then Text7 = tCltes("Telefono")
        If tCltes("Fax") <> "" Then Text7 = Text7 & " / " & tCltes("Fax")
        Traigo Me, "Ciudades", "Codigo", tCltes("Localidad"), "Descripcion", Text8
        If tCltes("e-mail") <> "" Then Text9 = tCltes("e-mail")
        If tCltes("cod-postal") <> "" Then Text25 = tCltes("cod-postal")
        If tCltes("Cuit") <> "" Then Text10 = tCltes("Cuit")
        If tCltes("Contacto") <> "" Then Text11 = tCltes("Contacto")
    End If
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
    DateText1 = Date
    Text18 = "21"
    
    SSTab1.Tab = 0
    'StatusBar1.SimpleText = ""
    
    Erase Matriz()
    mFils = -1
    mCols = 10
    DBGrid1.Refresh
   
    cmdGuard.Enabled = False
    cmdElim.Enabled = False
    cmdImp.Enabled = False
    cmdNew.Enabled = False
   
    ProxCotiz
    
End Sub

Private Sub ProxCotiz()
    ContC.MoveFirst
    Text1 = ContC("Ultima") + 1
    Text2 = 0
End Sub

Private Sub TraerCostos()
    'Traigo precio de costo + porcentaje para cotizar
    listA.Index = "Activa"
    listA.Seek "=", "S"
    If Not listA.NoMatch Then
        xList = listA("Codigo")
    
        LisIt.Index = "Lista+Art"
        LisIt.Seek "=", xList, Combo5.Tag
        If LisIt.NoMatch Then
            CostoU = 0
            PcioU = 0
        Else
            CostoU = LisIt("Costo")
            If Text14 <> "" Then
                PcioU = CostoU + CostoU * CDbl(Text14) / 100
            Else
                PcioU = CostoU
            End If
        End If
        Text15 = Format(PcioU, "Fixed")
    End If
    
    'Traigo kgs
    ArtDim.Index = "Articulo"
    ArtDim.Seek "=", Combo5.Tag
    If ArtDim.NoMatch Then
        Peso = 0
    Else
        Peso = ArtDim("Peso_Base")
    End If
    Text21 = Peso
    
                
    If Text21 <> "" Then Text23 = CDbl(Text13) * CDbl(Text21)
    If Text15 <> "" Then Text24 = Format(CDbl(Text13) * CDbl(Text15), "Fixed")

End Sub

Private Sub TraerDatos()
    If Cotiz("Fecha") <> "" Then DateText1.Text = Cotiz("Fecha")
    If Cotiz("Porc_recargo") <> "" Then Text12.Text = Cotiz("Porc_Recargo")
    Traigo Me, "Clientes", "Codigo", Cotiz("IdCliente"), "Razon-Social", Combo1
    DatosClte
    If Cotiz("Contacto") <> "" Then Text11.Text = Cotiz("Contacto")
    Traigo Me, "Plazos", "IdPlazo", Cotiz("IdPlazo_entrega"), "Descripcion", Combo2
    If Cotiz("Lugar_entrega") <> "" Then Text3.Text = Cotiz("Lugar_entrega")
    If Cotiz("Flete") <> "" Then Text4.Text = Cotiz("Flete")
    If Cotiz("Observaciones") <> "" Then Text5.Text = Cotiz("Observaciones")
    Traigo Me, "Formas de Pago", "Codigo", Cotiz("IdForma_Pago"), "Descripcion", Combo3
    Traigo Me, "Vigencias", "IdVigencia", Cotiz("IdVigencia"), "Descripcion", Combo4
    Text16 = Cotiz("Total_kgs")
    Text17 = Cotiz("Importe")
    Text18 = Cotiz("Porc_IVA")
    Text19 = Cotiz("Imp_IVA")
    Text20 = Cotiz("Imp_Total")
    Text27 = Cotiz("Porc_IIBB")
    Text28 = Cotiz("Imp_IIBB")
    If Cotiz("Obs_FPago") <> "" Then Text26 = Cotiz("Obs_FPago")
    TraerItems
End Sub

Private Sub TraerItems()
    mFils = -1
    Erase Matriz
    xCons = "Detalle_Cotiz"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Nro = Text1
    Qry!Ver = Text2
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils = Snp.RecordCount
        ReDim Matriz(mCols, mFils)
        For i = 0 To mFils - 1
            Matriz(0, i) = i + 1
            Matriz(2, i) = Snp("Identificacion")
            Matriz(1, i) = Snp("Cantidad")
            Matriz(3, i) = Snp("Kgs_unit")
            Matriz(4, i) = Snp("Kgs_total")
            Matriz(5, i) = Snp("Porc_Recargo")
            Matriz(6, i) = Snp("Articulo")
            Matriz(7, i) = Snp("Pcio_Unit")
            Matriz(8, i) = Snp("Pcio_Total")

            If i < mFils - 1 Then Snp.MoveNext
        Next i
    End If
    DBGrid1.Enabled = True
    DBGrid1.Refresh
    Screen.MousePointer = 0
    Set Snp = Nothing
End Sub


Private Sub Validar()
    Valido Me, "Clientes", "Razon-Social", Combo1.Text, "Codigo", Combo1
    If EncontroVal = 1 Then
        Combo1.Text = ""
        Combo1.Tag = ""
        Combo1.SetFocus
        Exit Sub
    End If

    Valido Me, "Plazos", "Descripcion", Combo2.Text, "IdPlazo", Combo2
    If EncontroVal = 1 Then
        Combo2.Text = ""
        Combo2.Tag = ""
        Combo2.SetFocus
        Exit Sub
    End If

    Valido Me, "Formas de Pago", "Descripcion", Combo3.Text, "Codigo", Combo3
    If EncontroVal = 1 Then
        Combo3.Text = ""
        Combo3.Tag = ""
        Combo3.SetFocus
        Exit Sub
    End If

    Valido Me, "Vigencias", "Descripcion", Combo4.Text, "IdVigencia", Combo4
    If EncontroVal = 1 Then
        Combo4.Text = ""
        Combo4.Tag = ""
        Combo4.SetFocus
        Exit Sub
    End If

End Sub

Private Sub ValidarItem()
    Valido Me, "Articulos", "Identificacion", Combo5.Text, "Codigo", Combo5
    If EncontroVal = 1 Then
        Combo5.Text = ""
        Combo5.Tag = ""
        Combo5.SetFocus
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
    Else
        If Not IsNumeric(Text14) Then
            EncontroVal = 1
            Text14 = ""
            Text14.SetFocus
            Exit Sub
        End If
    End If
    If Text15 = "" Then
        EncontroVal = 1
        Text15.SetFocus
        Exit Sub
    Else
        If Not IsNumeric(Text15) Then
            EncontroVal = 1
            Text15 = ""
            Text15.SetFocus
            Exit Sub
        End If
    End If
End Sub

Private Sub cmdAdd_Click()
    SetFields True
    LimpiarItem
    Text14 = Text12
    Op = "A"
    Combo5.SetFocus
End Sub

Private Sub cmdCancel_Click()
    Limpiar
    SetButtons False
    SetFields False
    Text1.SetFocus
End Sub

Private Sub cmdCons_Click()
    gCtz = 0
    gVer = 0
    ConsCotiz.Show 1
    If gCtz > 0 Then
        Text1 = gCtz
        Text2 = gVer
        
        Text2_KeyPress (13)
    End If
End Sub

Private Sub cmdDel_Click()
    Op = "B"
    Text22 = ""
    Frame1.Visible = True
    Text22.SetFocus
End Sub

Private Sub cmdEdit_Click()
    Op = "M"
    Text22 = ""
    Frame1.Visible = True
    Text22.SetFocus
End Sub

Private Sub cmdElim_Click()
    If InStr(Permiso, "B") = 0 Then
        MsgBox "No tiene autorización para dar de Baja", vbCritical
        Exit Sub
    End If
        
    R = MsgBox("¿Confirma la eliminación de la cotización Nº " & Text1.Text & "/" & Text2.Text & "?", 36)
    If R = 6 Then
        DB.Execute "Delete * from COTIZACIONES where NRO_COTIZACION = " & Text1.Text & " and VERSION = " & Text2.Text
        DB.Execute "Delete * from COTIZACIONES_ITEMS where NRO_COTIZACION = " & Text1.Text & " and VERSION = " & Text2.Text
    End If
    cmdCancel_Click

End Sub

Private Sub cmdGuard_Click()
    EncontroVal = 0
    Validar
    If EncontroVal = 0 Then Guardar
End Sub


Private Sub cmdImp_Click()
    If Text1.Text = "" Or Text2.Text = "" Then Exit Sub
    If InStr(Permiso, "I") = 0 Then
        MsgBox "No tiene autorización para Imprimir", vbCritical
        Exit Sub
    End If
 
    IM.Execute "Delete * from IMPRESION"
    Set tbImp = IM.OpenRecordset("IMPRESION")
    
    For linea = 0 To mFils - 1
        tbImp.AddNew
        'Cabecera
        tbImp("0") = Text1.Text & "/" & Text2.Text
        tbImp("1") = Combo1.Text
        tbImp("2") = DateText1.Text
        If Text6 <> "" Then tbImp("3") = Text6.Text
        If Text7 <> "" Then tbImp("4") = Text7.Text
        If Text8 <> "" Then tbImp("5") = Text8.Text
        If Text9 <> "" Then tbImp("6") = Text9.Text
        If Text10 <> "" Then tbImp("7") = Text10.Text
        If Text11 <> "" Then tbImp("8") = Text11.Text
        If Text25.Text <> "" Then tbImp("27") = Text25.Text
        tbImp("9") = Combo2.Text
        If Text3 <> "" Then tbImp("10") = Text3.Text
        If Text4 <> "" Then tbImp("11") = Text4.Text
        If Text5 <> "" Then tbImp("12") = Text5.Text
        tbImp("13") = Combo3.Text
        tbImp("14") = Combo4.Text
        If Text26 <> "" Then tbImp("28") = Text26
        If Text16 <> "" Then tbImp("15") = APunto(Text16)
        If Text17 <> "" Then tbImp("16") = APunto(Text17)
        If Text18 <> "" Then tbImp("17") = APunto(Text18)
        If Text19 <> "" Then tbImp("18") = APunto(Text19)
        If Text20 <> "" Then tbImp("19") = APunto(Text20)
        If Text27 <> "" Then tbImp("31") = APunto(Text27)
        If Text28 <> "" Then tbImp("32") = APunto(Text28)
        'Detalle
        tbImp("20") = Matriz(0, linea)
        tbImp("21") = Matriz(1, linea)
        tbImp("22") = Matriz(2, linea)
        tbImp("23") = APunto(Matriz(3, linea))
        tbImp("24") = APunto(Matriz(4, linea))
        tbImp("25") = APunto(Matriz(7, linea))
        tbImp("26") = APunto(Matriz(8, linea))
        'Imprimir % rentabilidad
        If Check1.Value = 1 Then
            tbImp("29") = Matriz(5, linea)
            tbImp("30") = "% Rent."
        End If
                
        tbImp.Update
    Next linea

    Listado "\Costos\Cotizacion", CrystalReport1
End Sub

Private Sub cmdNew_Click()
    R = MsgBox("¿Confirma la creación de una nueva versión a partir de la actual?", 36)
    If R = 6 Then
        'Dejo todo igual, menos el nro. de versión
        Set rVer = DB.OpenRecordset("SELECT MAX(Version) AS MaxVer FROM Cotizaciones " _
                & "WHERE Nro_Cotizacion = " & Text1.Text)
        If rVer.RecordCount > 0 Then
            rVer.MoveFirst
            PrxVer = rVer("MaxVer") + 1
        End If
        Set rVer = Nothing
        Text2.Text = PrxVer
        Image1.Visible = True
        
        MsgBox "Se creará la versión Nº " & Text1.Text & " / " & Text2.Text, vbInformation
    End If
End Sub

Private Sub cmdNO_Click()
    SetFields False
    LimpiarItem
    cmdAdd.SetFocus
End Sub

Private Sub cmdSI_Click()
    EncontroVal = 0
    ValidarItem
    If EncontroVal = 0 Then
        AgregarItem
        LimpiarItem
        Frame1.Visible = False
        Text22 = ""
        SetFields False
        cmdAdd.SetFocus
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
        BCombo Me, Combo1, "Clientes", "Razon-Social", "CODIGO", 2, "", tCltes
        If Combo1.Tag <> "" Then
            DatosClte
            Text11.SetFocus
        End If
    End If
End Sub

Private Sub Combo2_GotFocus()
    Foco Combo2
End Sub


Private Sub Combo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo2, "Plazos", "Descripcion", "IdPlazo", 2, "", tPlazos
        If Combo2.Tag <> "" Then Text3.SetFocus
    End If
End Sub


Private Sub Combo3_GotFocus()
    Foco Combo3
End Sub


Private Sub Combo3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo3, "Formas de Pago", "Descripcion", "Codigo", 2, "", tFPago
        If Combo3.Tag <> "" Then
            If Combo3.Tag = 18 Then     '40% ADELANTADO PARA MANTENER OFERTA
                Text26.Text = ""
            Else
                Text26.Text = "PRECIO SUJETO A VARIACION"
            End If
        
            Combo4.SetFocus
        End If
    End If
End Sub


Private Sub Combo4_GotFocus()
    Foco Combo4
End Sub


Private Sub Combo4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo4, "Vigencias", "Descripcion", "IdVigencia", 2, "", tVigencias
        If Combo4.Tag <> "" Then
            If cmdAdd.Enabled = True Then cmdAdd.SetFocus
        End If
    End If
End Sub


Private Sub Combo5_GotFocus()
    Foco Combo5
    If Combo5 = "" Then
        Combo5 = "?"
        Combo5.SelStart = 1
    End If
End Sub


Private Sub Combo5_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo5, "Articulos", "IDENTIFICACION", "CODIGO", 2, "", tArtic
        If Combo5.Tag <> "" Then Text13.SetFocus
    End If
End Sub

Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateText1) Then Text12.SetFocus
    End If
End Sub


Private Sub DBGrid1_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    LeoDatosM ByVal RowBuf, StartLocation, ByVal ReadPriorRows, Matriz, ByVal mFils
End Sub


Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Consultar", vbCritical
        Unload Me
    End If
End Sub

Private Sub GuardarItems()
    DB.Execute "Delete * from COTIZACIONES_ITEMS where NRO_COTIZACION = " & Text1.Text & " and VERSION = " & Text2.Text
    For F = 0 To mFils - 1
        CotizIt.AddNew
        CotizIt("Nro_Cotizacion") = Text1.Text
        CotizIt("Version") = Text2.Text
        CotizIt("Articulo") = Matriz(6, F)
        If Matriz(1, F) <> "" Then CotizIt("Cantidad") = Matriz(1, F)
        If Matriz(3, F) <> "" Then CotizIt("Kgs_unit") = Matriz(3, F)
        If Matriz(4, F) <> "" Then CotizIt("Kgs_total") = Matriz(4, F)
        If Matriz(5, F) <> "" Then CotizIt("Porc_Recargo") = Matriz(5, F)
        If Matriz(7, F) <> "" Then CotizIt("Pcio_Unit") = Matriz(7, F)
        If Matriz(8, F) <> "" Then CotizIt("Pcio_Total") = Matriz(8, F)
        CotizIt.Update
    Next F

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
        
    Cotiz.Index = "Nro"
    Cotiz.Seek "=", Text1.Text
    If Cotiz.NoMatch Then
        ContC.MoveFirst
        Prx = ContC("Ultima") + 1
        ContC.Edit
        ContC("Ultima") = Prx
        ContC.Update
        Text1.Text = Prx
        Text2 = 0
    End If
    
    Cotiz.Index = "Nro+Version"
    Cotiz.Seek "=", Text1.Text, Text2.Text
    If Cotiz.NoMatch Then
        Cotiz.AddNew
        Cotiz("Nro_Cotizacion") = Text1.Text
        Cotiz("Version") = Text2.Text
        Cotiz("IdStatus") = "PD"
    Else
        Cotiz.Edit
    End If
    If DateText1.Text <> "" Then Cotiz("Fecha") = DateText1.Text
    If Text12 <> "" Then Cotiz("Porc_Recargo") = Text12
    If Combo1.Tag <> "" Then Cotiz("IdCliente") = Combo1.Tag
    If Text11 <> "" Then Cotiz("Contacto") = Text11
    If Combo2.Tag <> "" Then Cotiz("IdPlazo_entrega") = Combo2.Tag
    If Text3 <> "" Then Cotiz("Lugar_entrega") = Text3
    If Text4 <> "" Then Cotiz("Flete") = Text4
    If Text5 <> "" Then Cotiz("Observaciones") = Text5
    If Text26.Text <> "" Then
        Cotiz("Obs_FPago") = Text26.Text
    Else
        Cotiz("Obs_FPago") = Null
    End If
    If Combo3.Tag <> "" Then Cotiz("IdForma_Pago") = Combo3.Tag
    If Combo4.Tag <> "" Then Cotiz("IdVigencia") = Combo4.Tag
    If Text16 <> "" Then Cotiz("Total_kgs") = Text16
    If Text17 <> "" Then Cotiz("Importe") = Text17
    If Text18 <> "" Then Cotiz("Porc_IVA") = Text18
    If Text19 <> "" Then Cotiz("Imp_IVA") = Text19
    If Text27 <> "" Then Cotiz("Porc_IIBB") = Text27
    If Text28 <> "" Then Cotiz("Imp_IIBB") = Text28
    If Text20 <> "" Then Cotiz("Imp_Total") = Text20
    
    listA.Index = "Activa"
    listA.Seek "=", "S"
    If Not listA.NoMatch Then Cotiz("Lista_Costo") = listA("Codigo")
    Cotiz.Update
    
    GuardarItems
    
    cmdCancel_Click
End Sub
Private Sub AgregarItem()
    If Op = "A" Then
        If mFils = -1 Then mFils = 0
        mFils = mFils + 1
        ReDim Preserve Matriz(mCols, mFils)
        
        Matriz(0, mFils - 1) = mFils
        Matriz(1, mFils - 1) = Text13
        Matriz(2, mFils - 1) = Combo5.Text
        Matriz(3, mFils - 1) = Text21
        Matriz(4, mFils - 1) = Text23
        Matriz(5, mFils - 1) = Text14
        Matriz(6, mFils - 1) = Combo5.Tag
        Matriz(7, mFils - 1) = Text15
        Matriz(8, mFils - 1) = Text24
    Else
        Fila = Val(Text22) - 1
        
        Matriz(0, Fila) = Fila + 1
        Matriz(1, Fila) = Text13
        Matriz(2, Fila) = Combo5.Text
        Matriz(3, Fila) = Text21
        Matriz(4, Fila) = Text23
        Matriz(5, Fila) = Text14
        Matriz(6, Fila) = Combo5.Tag
        Matriz(7, Fila) = Text15
        Matriz(8, Fila) = Text24
    End If
    DBGrid1.Refresh
    If Text17 <> "" Then
        Text17 = CDbl(Text17) + CDbl(Text24)
    Else
        Text17 = CDbl(Text24)
    End If
    If Text16 <> "" Then
        Text16 = CDbl(Text16) + CDbl(Text23)
    Else
        Text16 = CDbl(Text23)
    End If
End Sub

Private Sub BajarItem(F)
    If Matriz(1, F) <> "" Then Text13 = Matriz(1, F)
    If Matriz(2, F) <> "" Then Combo5.Text = Matriz(2, F)
    If Matriz(3, F) <> "" Then Text21 = Matriz(3, F)
    If Matriz(4, F) <> "" Then Text23 = Matriz(4, F)
    If Matriz(5, F) <> "" Then Text14 = Matriz(5, F)
    If Matriz(6, F) <> "" Then Combo5.Tag = Matriz(6, F)
    If Matriz(7, F) <> "" Then Text15 = Matriz(7, F)
    If Matriz(8, F) <> "" Then Text24 = Matriz(8, F)
End Sub

Private Sub Renumerar()
    For fr = 0 To mFils - 1
        Matriz(0, fr) = fr + 1
    Next fr
    DBGrid1.Refresh
End Sub
Private Sub LimpiarItem()
    Op = ""
    Combo5.Text = "": Combo5.Tag = "": Combo5.Clear
    Text13 = ""
    Text14 = ""
    Text15 = ""
    Text23 = ""
    Text24 = ""
    Text21 = ""
End Sub

Private Sub SetButtons(Estado)
    cmdAdd.Enabled = Estado
    cmdEdit.Enabled = Estado
    cmdDel.Enabled = Estado
End Sub

Private Sub Form_Load()
    Set Cotiz = DB.OpenRecordset("Cotizaciones")
    Set CotizIt = DB.OpenRecordset("Cotizaciones_Items")
    Set ContC = DB.OpenRecordset("Contador_Cotiz")
    Set tArtic = DB.OpenRecordset("Articulos")
    Set tPlazos = DB.OpenRecordset("Plazos")
    Set tVigencias = DB.OpenRecordset("Vigencias")
    Set tFPago = DB.OpenRecordset("Formas de Pago")
    Set tCltes = DB.OpenRecordset("Clientes")
    Set tLocal = DB.OpenRecordset("Ciudades")
    Set listA = DB.OpenRecordset("Costos")
    Set LisIt = DB.OpenRecordset("Costos Items")
    Set ArtDim = DB.OpenRecordset("Articulos_Dimensiones")
    
    Lleno tPlazos, Combo2, "Descripcion"
    Lleno tFPago, Combo3, "Descripcion"
    Lleno tVigencias, Combo4, "Descripcion"
    
    Limpiar
    SetButtons False
    SetFields False
'    Permiso = qPermisos(ByVal gbNivel, "CST01")
    Permiso = "ABMCI"
End Sub

Private Sub SetFields(Estado)
    Combo5.Enabled = Estado
    Text13.Enabled = Estado
    Text14.Enabled = Estado
    Text15.Enabled = Estado
    cmdSI.Enabled = Estado
    cmdNO.Enabled = Estado
End Sub

Private Sub Text1_GotFocus()
    Text1.SelStart = 0
    Text1.SelLength = Len(Text1)
End Sub


Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text1 = "" Then Text1 = 0
        Cotiz.Index = "Nro"
        Cotiz.Seek "=", Text1.Text
        If Cotiz.NoMatch Then
            Text2 = 0
            Image1.Visible = True
            Text2.SetFocus
        Else
            Image1.Visible = False
            'Traigo la última versión
            Set rVer = DB.OpenRecordset("SELECT MAX(Version) AS MaxVer FROM Cotizaciones " _
                    & "WHERE Nro_Cotizacion = " & Text1.Text)
            If rVer.RecordCount > 0 Then
                rVer.MoveFirst
                UltVer = rVer("MaxVer")
                PrxVer = rVer("MaxVer") + 1
            End If
            Set rVer = Nothing
            'Text2.Text = UltVer
            'Text2_KeyPress (13)
            Text2.Text = PrxVer
            Text2.SetFocus
        End If
        SSTab1.Tab = 0
    End If
End Sub


Private Sub Text11_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        SSTab1.Tab = 1
        Combo2.SetFocus
    End If
End Sub


Private Sub Text12_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text12 <> "" Then
            If IsNumeric(Text12) Then
                Text12 = Format(Text12, "Fixed")
                Combo1.SetFocus
            Else
                Text12 = ""
            End If
        End If
    End If
End Sub


Private Sub Text13_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text13 <> "" Then
            If IsNumeric(Text13) Then
                Text14.SetFocus
            Else
                Text13 = ""
            End If
        End If
    End If
End Sub


Private Sub Text14_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text14 <> "" Then
            If IsNumeric(Text14) Then
                TraerCostos
                Text15.SetFocus
            Else
                Text14 = ""
            End If
        End If
    End If
End Sub


Private Sub Text15_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text15 <> "" Then
            If IsNumeric(Text15) Then
                If Text13 <> "" Then Text24 = Format(CDbl(Text13) * CDbl(Text15), "Fixed")
                If cmdSI.Enabled = True Then cmdSI.SetFocus
            Else
                Text15 = ""
            End If
        End If
    End If
End Sub


Private Sub Text17_Change()
    If Text17 <> "" Then
        If Text18 <> "" Then
            Text19 = Format(CDbl(Text17) * CDbl(Text18) / 100, "Fixed")
       '     Text20 = Format(CDbl(Text17) + CDbl(Text19), "Fixed")
        End If
        If Text27 <> "" Then    'IIBB
            Text28 = Format(CDbl(Text17) * CDbl(Text27) / 100, "Fixed")
        End If
        '--------------------------------------------------------------------
        If Text19 = "" Then Text19 = 0
        If Text28 = "" Then Text28 = 0
        Text20 = Format(CDbl(Text17) + CDbl(Text19) + CDbl(Text28), "Fixed")
    End If
End Sub

Private Sub Text18_Change()
    If Text18 <> "" And Text17 <> "" Then
        Text19 = Format(CDbl(Text17) * CDbl(Text18) / 100, "Fixed")
        Text20 = Format(CDbl(Text17) + CDbl(Text19), "Fixed")
    End If
    If Text27 <> "" And Text17 <> "" Then
        Text28 = Format(CDbl(Text17) * CDbl(Text27) / 100, "Fixed")
    End If
    '------------------------------
    If Text17 <> "" And Text19 <> "" And Text28 <> "" Then
        Text20 = Format(CDbl(Text17) + CDbl(Text19) + CDbl(Text28), "Fixed")
    End If
End Sub

Private Sub Text2_GotFocus()
    Text2.SelStart = 0
    Text2.SelLength = Len(Text2)
End Sub


Private Sub Text2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text2 = "" Then Text2 = 0
        
        'Si no existía es la versión 0
        If Image1.Visible = True Then Text2 = 0
        
        Cotiz.Index = "Nro+Version"
        Cotiz.Seek "=", Text1.Text, Text2.Text
        If Cotiz.NoMatch Then
            Image1.Visible = True
            SetButtons True
            cmdImp.Enabled = True
            cmdElim.Enabled = False
            cmdNew.Enabled = False
            cmdGuard.Enabled = True
            
            Text3 = "En Planta Balcarce"
            Text4 = "Contratado"
            DateText1.SetFocus
        Else
            Image1.Visible = False
            SetButtons True
            cmdImp.Enabled = True
            cmdElim.Enabled = True
            cmdNew.Enabled = True
            cmdGuard.Enabled = True
            TraerDatos
            cmdCancel.SetFocus
        End If
    End If
End Sub


Private Sub Text21_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text21 <> "" Then
            If Text13 <> "" Then Text23 = CDbl(Text13) * CDbl(Text21)
            Text15.SetFocus
        End If
    End If
End Sub


Private Sub Text22_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text22 = "" Then Exit Sub
        If Not IsNumeric(Text22) Or Val(Text22) = 0 Or Val(Text22) > mFils Then
            Text22 = ""
            Exit Sub
        End If
        
        Fila = Val(Text22) - 1
        If Op = "B" Then
            R = MsgBox("¿Confirma la eliminación de " & Matriz(2, Fila) & "?", 36)
            If R = 6 Then
                Text17 = CDbl(Text17) - CDbl(Matriz(8, Fila))
                Text16 = CDbl(Text16) - CDbl(Matriz(4, Fila))
                BorroFilaM DBGrid1, ByVal Fila, Matriz, mFils, mCols
                DBGrid1.Refresh
                Renumerar
            End If
            LimpiarItem
            Text22 = ""
            If cmdAdd.Enabled = True Then cmdAdd.SetFocus
        Else
            SetFields True
            BajarItem (Fila)
            Text17 = CDbl(Text17) - CDbl(Matriz(8, Fila))
            Text16 = CDbl(Text16) - CDbl(Matriz(4, Fila))
            Combo5.SetFocus
        End If
        Frame1.Visible = False
    End If
End Sub


Private Sub Text27_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
    If Text18 <> "" And Text17 <> "" Then
        Text19 = Format(CDbl(Text17) * CDbl(Text18) / 100, "Fixed")
        Text20 = Format(CDbl(Text17) + CDbl(Text19), "Fixed")
    End If
    If Text27 <> "" And Text17 <> "" Then
        Text28 = Format(CDbl(Text17) * CDbl(Text27) / 100, "Fixed")
    End If
    '------------------------------
    If Text17 <> "" And Text19 <> "" And Text28 <> "" Then
        Text20 = Format(CDbl(Text17) + CDbl(Text19) + CDbl(Text28), "Fixed")
    End If
    End If
End Sub


Private Sub Text3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text4.SetFocus
    End If
End Sub


Private Sub Text4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text5.SetFocus
    End If
End Sub


Private Sub Text5_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Combo3.SetFocus
    End If
End Sub


