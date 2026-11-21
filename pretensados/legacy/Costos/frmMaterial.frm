VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form frmMaterial 
   Appearance      =   0  'Flat
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Materiales e Insumos"
   ClientHeight    =   6030
   ClientLeft      =   2130
   ClientTop       =   2055
   ClientWidth     =   8430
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
   HelpContextID   =   240
   Icon            =   "frmMaterial.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6030
   ScaleWidth      =   8430
   StartUpPosition =   1  'CenterOwner
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   120
      Top             =   240
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
      WindowShowRefreshBtn=   -1  'True
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   2415
      Left            =   120
      TabIndex        =   97
      Top             =   2400
      Width           =   8175
      _ExtentX        =   14420
      _ExtentY        =   4260
      _Version        =   393216
      TabOrientation  =   1
      Style           =   1
      Tabs            =   22
      Tab             =   20
      TabsPerRow      =   9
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
      TabCaption(0)   =   "Columnas"
      TabPicture(0)   =   "frmMaterial.frx":0442
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "cmdAdd"
      Tab(0).Control(1)=   "Combo3"
      Tab(0).Control(2)=   "Combo4"
      Tab(0).Control(3)=   "Text2"
      Tab(0).Control(4)=   "Text3"
      Tab(0).Control(5)=   "cmdUp"
      Tab(0).Control(6)=   "Command1"
      Tab(0).ControlCount=   7
      TabCaption(1)   =   "Módulos"
      TabPicture(1)   =   "frmMaterial.frx":045E
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Combo3m"
      Tab(1).Control(1)=   "Combo4m"
      Tab(1).Control(2)=   "Text2m"
      Tab(1).Control(3)=   "Text3m"
      Tab(1).Control(4)=   "cmdUpM"
      Tab(1).Control(5)=   "Command1m"
      Tab(1).Control(6)=   "cmdAddM"
      Tab(1).ControlCount=   7
      TabCaption(2)   =   "Cenefas"
      TabPicture(2)   =   "frmMaterial.frx":047A
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Label6"
      Tab(2).Control(1)=   "Label7"
      Tab(2).Control(2)=   "Command1c"
      Tab(2).Control(3)=   "cmdUpC"
      Tab(2).Control(4)=   "Text3c"
      Tab(2).Control(5)=   "Text2c"
      Tab(2).Control(6)=   "Combo4c"
      Tab(2).Control(7)=   "Combo3c"
      Tab(2).Control(8)=   "cmdAddC"
      Tab(2).Control(9)=   "Text2c_p"
      Tab(2).Control(10)=   "Command1c_p"
      Tab(2).Control(11)=   "cmdAddc_p"
      Tab(2).ControlCount=   12
      TabCaption(3)   =   "Tapas Mód."
      TabPicture(3)   =   "frmMaterial.frx":0496
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "Label8"
      Tab(3).Control(1)=   "Label9"
      Tab(3).Control(2)=   "Combo3tm"
      Tab(3).Control(3)=   "Combo4tm"
      Tab(3).Control(4)=   "Text2tm"
      Tab(3).Control(5)=   "Text3tm"
      Tab(3).Control(6)=   "cmdUpTm"
      Tab(3).Control(7)=   "Command1tm"
      Tab(3).Control(8)=   "Command1tm_p"
      Tab(3).Control(9)=   "Text2tm_p"
      Tab(3).Control(10)=   "cmdAddTm"
      Tab(3).Control(11)=   "cmdAddtm_p"
      Tab(3).ControlCount=   12
      TabCaption(4)   =   "Crucetas"
      TabPicture(4)   =   "frmMaterial.frx":04B2
      Tab(4).ControlEnabled=   0   'False
      Tab(4).Control(0)=   "Label10"
      Tab(4).Control(1)=   "Label11"
      Tab(4).Control(2)=   "Text2cr_p"
      Tab(4).Control(3)=   "Command1cr_p"
      Tab(4).Control(4)=   "Command1cr"
      Tab(4).Control(5)=   "cmdUpCr"
      Tab(4).Control(6)=   "Text3cr"
      Tab(4).Control(7)=   "Text2cr"
      Tab(4).Control(8)=   "Combo4cr"
      Tab(4).Control(9)=   "Combo3cr"
      Tab(4).Control(10)=   "cmdAddcr"
      Tab(4).Control(11)=   "cmdAddcr_p"
      Tab(4).ControlCount=   12
      TabCaption(5)   =   "Vínculos"
      TabPicture(5)   =   "frmMaterial.frx":04CE
      Tab(5).ControlEnabled=   0   'False
      Tab(5).Control(0)=   "Label12"
      Tab(5).Control(1)=   "Label13"
      Tab(5).Control(2)=   "Text2v_p"
      Tab(5).Control(3)=   "Command1v_p"
      Tab(5).Control(4)=   "Command1v"
      Tab(5).Control(5)=   "cmdUpV"
      Tab(5).Control(6)=   "Text3v"
      Tab(5).Control(7)=   "Text2v"
      Tab(5).Control(8)=   "Combo4v"
      Tab(5).Control(9)=   "Combo3v"
      Tab(5).Control(10)=   "cmdAddV"
      Tab(5).Control(11)=   "cmdAddv_p"
      Tab(5).ControlCount=   12
      TabCaption(6)   =   "Ménsulas"
      TabPicture(6)   =   "frmMaterial.frx":04EA
      Tab(6).ControlEnabled=   0   'False
      Tab(6).Control(0)=   "Label14"
      Tab(6).Control(1)=   "Label15"
      Tab(6).Control(2)=   "Text2mn"
      Tab(6).Control(3)=   "Text2mn_p"
      Tab(6).Control(4)=   "Command1mn"
      Tab(6).Control(5)=   "Command1mn_p"
      Tab(6).Control(6)=   "cmdAddmn"
      Tab(6).Control(7)=   "cmdAddmn_p"
      Tab(6).Control(8)=   "Combo3mn"
      Tab(6).Control(9)=   "Combo4mn"
      Tab(6).Control(10)=   "Text3mn"
      Tab(6).Control(11)=   "cmdUpMn"
      Tab(6).ControlCount=   12
      TabCaption(7)   =   "Barrales"
      TabPicture(7)   =   "frmMaterial.frx":0506
      Tab(7).ControlEnabled=   0   'False
      Tab(7).Control(0)=   "Combo3b"
      Tab(7).Control(1)=   "Combo4b"
      Tab(7).Control(2)=   "Text2b"
      Tab(7).Control(3)=   "Text3b"
      Tab(7).Control(4)=   "cmdUpB"
      Tab(7).Control(5)=   "Command1B"
      Tab(7).Control(6)=   "cmdAddB"
      Tab(7).ControlCount=   7
      TabCaption(8)   =   "Dados"
      TabPicture(8)   =   "frmMaterial.frx":0522
      Tab(8).ControlEnabled=   0   'False
      Tab(8).Control(0)=   "Label16"
      Tab(8).Control(1)=   "Label17"
      Tab(8).Control(2)=   "cmdUpD"
      Tab(8).Control(3)=   "Text3d"
      Tab(8).Control(4)=   "Combo4d"
      Tab(8).Control(5)=   "Combo3d"
      Tab(8).Control(6)=   "Command1d_p"
      Tab(8).Control(7)=   "Command1d"
      Tab(8).Control(8)=   "Text2d_p"
      Tab(8).Control(9)=   "Text2d"
      Tab(8).Control(10)=   "cmdAddD"
      Tab(8).Control(11)=   "cmdAddD_p"
      Tab(8).ControlCount=   12
      TabCaption(9)   =   "Plataformas"
      TabPicture(9)   =   "frmMaterial.frx":053E
      Tab(9).ControlEnabled=   0   'False
      Tab(9).Control(0)=   "Label18"
      Tab(9).Control(1)=   "Label19"
      Tab(9).Control(2)=   "cmdUpP"
      Tab(9).Control(3)=   "Text3p"
      Tab(9).Control(4)=   "Combo4p"
      Tab(9).Control(5)=   "Combo3p"
      Tab(9).Control(6)=   "Command1P_p"
      Tab(9).Control(7)=   "Command1P"
      Tab(9).Control(8)=   "Text2p_p"
      Tab(9).Control(9)=   "Text2p"
      Tab(9).Control(10)=   "cmdAddP"
      Tab(9).Control(11)=   "cmdAddP_p"
      Tab(9).ControlCount=   12
      TabCaption(10)  =   "Anclajes"
      TabPicture(10)  =   "frmMaterial.frx":055A
      Tab(10).ControlEnabled=   0   'False
      Tab(10).Control(0)=   "Label20"
      Tab(10).Control(1)=   "Label21"
      Tab(10).Control(2)=   "Combo3a"
      Tab(10).Control(3)=   "Combo4a"
      Tab(10).Control(4)=   "Text2a"
      Tab(10).Control(5)=   "Text3a"
      Tab(10).Control(6)=   "cmdUpA"
      Tab(10).Control(7)=   "Command1a"
      Tab(10).Control(8)=   "Command1a_p"
      Tab(10).Control(9)=   "Text2a_p"
      Tab(10).Control(10)=   "cmdAddA"
      Tab(10).Control(11)=   "cmdAddA_p"
      Tab(10).ControlCount=   12
      TabCaption(11)  =   "Bases"
      TabPicture(11)  =   "frmMaterial.frx":0576
      Tab(11).ControlEnabled=   0   'False
      Tab(11).Control(0)=   "Label22"
      Tab(11).Control(1)=   "Label23"
      Tab(11).Control(2)=   "Combo3bs"
      Tab(11).Control(3)=   "Combo4bs"
      Tab(11).Control(4)=   "Text2bs"
      Tab(11).Control(5)=   "Text3bs"
      Tab(11).Control(6)=   "cmdUpBs"
      Tab(11).Control(7)=   "Command1bs"
      Tab(11).Control(8)=   "Command1bs_p"
      Tab(11).Control(9)=   "Text2bs_p"
      Tab(11).Control(10)=   "cmdAddBs"
      Tab(11).Control(11)=   "cmdAddBs_p"
      Tab(11).ControlCount=   12
      TabCaption(12)  =   "Lajas"
      TabPicture(12)  =   "frmMaterial.frx":0592
      Tab(12).ControlEnabled=   0   'False
      Tab(12).Control(0)=   "Label24"
      Tab(12).Control(1)=   "Label25"
      Tab(12).Control(2)=   "Combo3l"
      Tab(12).Control(3)=   "Combo4l"
      Tab(12).Control(4)=   "Text2l"
      Tab(12).Control(5)=   "Text3l"
      Tab(12).Control(6)=   "cmdUpL"
      Tab(12).Control(7)=   "Command1L"
      Tab(12).Control(8)=   "Command1L_p"
      Tab(12).Control(9)=   "Text2l_p"
      Tab(12).Control(10)=   "cmdAddL"
      Tab(12).Control(11)=   "cmdAddL_p"
      Tab(12).ControlCount=   12
      TabCaption(13)  =   "Mojones"
      TabPicture(13)  =   "frmMaterial.frx":05AE
      Tab(13).ControlEnabled=   0   'False
      Tab(13).Control(0)=   "Label26"
      Tab(13).Control(1)=   "Label27"
      Tab(13).Control(2)=   "Combo3mj"
      Tab(13).Control(3)=   "Combo4mj"
      Tab(13).Control(4)=   "Text2mj"
      Tab(13).Control(5)=   "Text3mj"
      Tab(13).Control(6)=   "cmdUpMj"
      Tab(13).Control(7)=   "Command1mj"
      Tab(13).Control(8)=   "Command1mj_p"
      Tab(13).Control(9)=   "Text2mj_p"
      Tab(13).Control(10)=   "cmdAddMj"
      Tab(13).Control(11)=   "cmdAddMj_p"
      Tab(13).ControlCount=   12
      TabCaption(14)  =   "Pilares"
      TabPicture(14)  =   "frmMaterial.frx":05CA
      Tab(14).ControlEnabled=   0   'False
      Tab(14).Control(0)=   "Label28"
      Tab(14).Control(1)=   "Label29"
      Tab(14).Control(2)=   "Combo3pi"
      Tab(14).Control(3)=   "Combo4pi"
      Tab(14).Control(4)=   "Text2pi"
      Tab(14).Control(5)=   "Text3pi"
      Tab(14).Control(6)=   "cmdUpPi"
      Tab(14).Control(7)=   "Command1pi"
      Tab(14).Control(8)=   "Command1pi_p"
      Tab(14).Control(9)=   "Text2pi_p"
      Tab(14).Control(10)=   "cmdAddPi"
      Tab(14).Control(11)=   "cmdAddPi_p"
      Tab(14).ControlCount=   12
      TabCaption(15)  =   "Postes"
      TabPicture(15)  =   "frmMaterial.frx":05E6
      Tab(15).ControlEnabled=   0   'False
      Tab(15).Control(0)=   "Label30"
      Tab(15).Control(1)=   "Label31"
      Tab(15).Control(2)=   "Combo3po"
      Tab(15).Control(3)=   "Combo4po"
      Tab(15).Control(4)=   "Text2po"
      Tab(15).Control(5)=   "Text3po"
      Tab(15).Control(6)=   "cmdUpPo"
      Tab(15).Control(7)=   "Command1Po"
      Tab(15).Control(8)=   "Command1Po_p"
      Tab(15).Control(9)=   "Text2po_p"
      Tab(15).Control(10)=   "cmdAddPo"
      Tab(15).Control(11)=   "cmdAddPo_p"
      Tab(15).ControlCount=   12
      TabCaption(16)  =   "Vigas"
      TabPicture(16)  =   "frmMaterial.frx":0602
      Tab(16).ControlEnabled=   0   'False
      Tab(16).Control(0)=   "Label32"
      Tab(16).Control(1)=   "Label33"
      Tab(16).Control(2)=   "Combo3vg"
      Tab(16).Control(3)=   "Combo4vg"
      Tab(16).Control(4)=   "Text2vg"
      Tab(16).Control(5)=   "Text3vg"
      Tab(16).Control(6)=   "cmdUpVg"
      Tab(16).Control(7)=   "Command1Vg"
      Tab(16).Control(8)=   "Command2Vg_p"
      Tab(16).Control(9)=   "Text2vg_p"
      Tab(16).Control(10)=   "cmdAddVg"
      Tab(16).Control(11)=   "cmdAddVg_p"
      Tab(16).ControlCount=   12
      TabCaption(17)  =   "Perfiles"
      TabPicture(17)  =   "frmMaterial.frx":061E
      Tab(17).ControlEnabled=   0   'False
      Tab(17).Control(0)=   "Label34"
      Tab(17).Control(1)=   "Label35"
      Tab(17).Control(2)=   "Text2Pe_P"
      Tab(17).Control(3)=   "Command1Pe_p"
      Tab(17).Control(4)=   "Command1Pe"
      Tab(17).Control(5)=   "cmdUpPe"
      Tab(17).Control(6)=   "Text3Pe"
      Tab(17).Control(7)=   "Text2Pe"
      Tab(17).Control(8)=   "Combo4Pe"
      Tab(17).Control(9)=   "Combo3Pe"
      Tab(17).Control(10)=   "cmdAddPe"
      Tab(17).Control(11)=   "cmdAddPe_p"
      Tab(17).ControlCount=   12
      TabCaption(18)  =   "Vigas Puente"
      TabPicture(18)  =   "frmMaterial.frx":063A
      Tab(18).ControlEnabled=   0   'False
      Tab(18).Control(0)=   "Label36"
      Tab(18).Control(1)=   "Label37"
      Tab(18).Control(2)=   "Text2vp_p"
      Tab(18).Control(3)=   "Command2Vp_p"
      Tab(18).Control(4)=   "Command1Vp"
      Tab(18).Control(5)=   "cmdUpVp"
      Tab(18).Control(6)=   "Text3vp"
      Tab(18).Control(7)=   "Text2vp"
      Tab(18).Control(8)=   "Combo4vp"
      Tab(18).Control(9)=   "Combo3vp"
      Tab(18).Control(10)=   "cmdAddVp"
      Tab(18).Control(11)=   "cmdAddVp_p"
      Tab(18).ControlCount=   12
      TabCaption(19)  =   "Hº Elaborado"
      TabPicture(19)  =   "frmMaterial.frx":0656
      Tab(19).ControlEnabled=   0   'False
      Tab(19).Control(0)=   "Label38"
      Tab(19).Control(1)=   "Label39"
      Tab(19).Control(2)=   "Combo3he"
      Tab(19).Control(3)=   "Combo4he"
      Tab(19).Control(4)=   "Text2he"
      Tab(19).Control(5)=   "Text3he"
      Tab(19).Control(6)=   "cmdUpHe"
      Tab(19).Control(7)=   "Command1He"
      Tab(19).Control(8)=   "Command1He_p"
      Tab(19).Control(9)=   "Text2he_p"
      Tab(19).Control(10)=   "cmdAddHe"
      Tab(19).Control(11)=   "cmdAddHe_p"
      Tab(19).ControlCount=   12
      TabCaption(20)  =   "Doble T-9"
      TabPicture(20)  =   "frmMaterial.frx":0672
      Tab(20).ControlEnabled=   -1  'True
      Tab(20).Control(0)=   "cmdAddT9"
      Tab(20).Control(0).Enabled=   0   'False
      Tab(20).Control(1)=   "Combo3T9"
      Tab(20).Control(1).Enabled=   0   'False
      Tab(20).Control(2)=   "Combo4T9"
      Tab(20).Control(2).Enabled=   0   'False
      Tab(20).Control(3)=   "Text2T9"
      Tab(20).Control(3).Enabled=   0   'False
      Tab(20).Control(4)=   "Text3T9"
      Tab(20).Control(4).Enabled=   0   'False
      Tab(20).Control(5)=   "cmdUpT9"
      Tab(20).Control(5).Enabled=   0   'False
      Tab(20).Control(6)=   "Command1T9"
      Tab(20).Control(6).Enabled=   0   'False
      Tab(20).ControlCount=   7
      TabCaption(21)  =   "Doble T-10"
      TabPicture(21)  =   "frmMaterial.frx":068E
      Tab(21).ControlEnabled=   0   'False
      Tab(21).Control(0)=   "cmdAddT10"
      Tab(21).Control(1)=   "Combo3T10"
      Tab(21).Control(2)=   "Combo4T10"
      Tab(21).Control(3)=   "Text2T10"
      Tab(21).Control(4)=   "Text3T10"
      Tab(21).Control(5)=   "Command1T10"
      Tab(21).Control(6)=   "cmdUpT10"
      Tab(21).ControlCount=   7
      Begin VB.CommandButton cmdUpT10 
         Height          =   315
         Left            =   -68400
         Picture         =   "frmMaterial.frx":06AA
         Style           =   1  'Graphical
         TabIndex        =   250
         ToolTipText     =   "Subir ítem"
         Top             =   720
         Width           =   255
      End
      Begin VB.CommandButton Command1T10 
         Height          =   315
         Left            =   -68040
         Picture         =   "frmMaterial.frx":09B4
         Style           =   1  'Graphical
         TabIndex        =   249
         ToolTipText     =   "Limpiar fórmula"
         Top             =   240
         Width           =   255
      End
      Begin VB.TextBox Text3T10 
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   -69720
         TabIndex        =   248
         Text            =   "Text3"
         Top             =   720
         Width           =   1212
      End
      Begin VB.TextBox Text2T10 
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
         Left            =   -74160
         Locked          =   -1  'True
         TabIndex        =   247
         Text            =   "Text2"
         Top             =   300
         Width           =   5655
      End
      Begin VB.ComboBox Combo4T10 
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
         Left            =   -70920
         Sorted          =   -1  'True
         TabIndex        =   246
         Text            =   "Combo4"
         Top             =   720
         Width           =   1095
      End
      Begin VB.ComboBox Combo3T10 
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
         Left            =   -74160
         Sorted          =   -1  'True
         TabIndex        =   245
         Text            =   "Combo3"
         Top             =   720
         Width           =   3135
      End
      Begin VB.CommandButton cmdAddT10 
         Height          =   315
         Left            =   -68400
         Picture         =   "frmMaterial.frx":0CBE
         Style           =   1  'Graphical
         TabIndex        =   244
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   240
         Width           =   255
      End
      Begin VB.CommandButton Command1T9 
         Height          =   315
         Left            =   6720
         Picture         =   "frmMaterial.frx":0FC8
         Style           =   1  'Graphical
         TabIndex        =   243
         ToolTipText     =   "Limpiar fórmula"
         Top             =   240
         Width           =   255
      End
      Begin VB.CommandButton cmdUpT9 
         Height          =   315
         Left            =   6480
         Picture         =   "frmMaterial.frx":12D2
         Style           =   1  'Graphical
         TabIndex        =   242
         ToolTipText     =   "Subir ítem"
         Top             =   720
         Width           =   255
      End
      Begin VB.TextBox Text3T9 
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   5160
         TabIndex        =   241
         Text            =   "Text3"
         Top             =   720
         Width           =   1212
      End
      Begin VB.TextBox Text2T9 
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
         Left            =   720
         Locked          =   -1  'True
         TabIndex        =   240
         Text            =   "Text2"
         Top             =   300
         Width           =   5655
      End
      Begin VB.ComboBox Combo4T9 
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
         Left            =   3960
         Sorted          =   -1  'True
         TabIndex        =   239
         Text            =   "Combo4"
         Top             =   720
         Width           =   1095
      End
      Begin VB.ComboBox Combo3T9 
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
         Left            =   720
         Sorted          =   -1  'True
         TabIndex        =   238
         Text            =   "Combo3"
         Top             =   720
         Width           =   3135
      End
      Begin VB.CommandButton cmdAddT9 
         Height          =   315
         Left            =   6480
         Picture         =   "frmMaterial.frx":15DC
         Style           =   1  'Graphical
         TabIndex        =   237
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   240
         Width           =   255
      End
      Begin VB.CommandButton cmdAddHe_p 
         Height          =   315
         Left            =   -68520
         Picture         =   "frmMaterial.frx":18E6
         Style           =   1  'Graphical
         TabIndex        =   216
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   600
         Width           =   255
      End
      Begin VB.CommandButton cmdAddHe 
         Height          =   315
         Left            =   -68520
         Picture         =   "frmMaterial.frx":1BF0
         Style           =   1  'Graphical
         TabIndex        =   213
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   240
         Width           =   255
      End
      Begin VB.TextBox Text2he_p 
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
         Left            =   -73440
         Locked          =   -1  'True
         TabIndex        =   215
         Text            =   "Text2"
         Top             =   600
         Width           =   4815
      End
      Begin VB.CommandButton Command1He_p 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":1EFA
         Style           =   1  'Graphical
         TabIndex        =   217
         ToolTipText     =   "Limpiar fórmula"
         Top             =   600
         Width           =   255
      End
      Begin VB.CommandButton Command1He 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":2204
         Style           =   1  'Graphical
         TabIndex        =   214
         ToolTipText     =   "Limpiar fórmula"
         Top             =   240
         Width           =   255
      End
      Begin VB.CommandButton cmdUpHe 
         Height          =   315
         Left            =   -68520
         Picture         =   "frmMaterial.frx":250E
         Style           =   1  'Graphical
         TabIndex        =   221
         ToolTipText     =   "Subir ítem"
         Top             =   960
         Width           =   255
      End
      Begin VB.TextBox Text3he 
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   -69840
         TabIndex        =   220
         Text            =   "Text3"
         Top             =   960
         Width           =   1212
      End
      Begin VB.TextBox Text2he 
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
         Left            =   -73440
         Locked          =   -1  'True
         TabIndex        =   212
         Text            =   "Text2"
         Top             =   240
         Width           =   4815
      End
      Begin VB.ComboBox Combo4he 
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
         Left            =   -71040
         Sorted          =   -1  'True
         TabIndex        =   219
         Text            =   "Combo4"
         Top             =   960
         Width           =   1095
      End
      Begin VB.ComboBox Combo3he 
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
         Left            =   -74280
         Sorted          =   -1  'True
         TabIndex        =   218
         Text            =   "Combo3"
         Top             =   960
         Width           =   3135
      End
      Begin VB.CommandButton cmdAddVp_p 
         Height          =   315
         Left            =   -68400
         Picture         =   "frmMaterial.frx":2818
         Style           =   1  'Graphical
         TabIndex        =   206
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   600
         Width           =   255
      End
      Begin VB.CommandButton cmdAddVp 
         Height          =   315
         Left            =   -68400
         Picture         =   "frmMaterial.frx":2B22
         Style           =   1  'Graphical
         TabIndex        =   203
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   240
         Width           =   255
      End
      Begin VB.ComboBox Combo3vp 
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
         Left            =   -74160
         Sorted          =   -1  'True
         TabIndex        =   208
         Text            =   "Combo3"
         Top             =   960
         Width           =   3135
      End
      Begin VB.ComboBox Combo4vp 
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
         Left            =   -70920
         Sorted          =   -1  'True
         TabIndex        =   209
         Text            =   "Combo4"
         Top             =   960
         Width           =   1095
      End
      Begin VB.TextBox Text2vp 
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
         Left            =   -73320
         Locked          =   -1  'True
         TabIndex        =   202
         Text            =   "Text2"
         Top             =   240
         Width           =   4815
      End
      Begin VB.TextBox Text3vp 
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   -69720
         TabIndex        =   210
         Text            =   "Text3"
         Top             =   960
         Width           =   1212
      End
      Begin VB.CommandButton cmdUpVp 
         Height          =   315
         Left            =   -68400
         Picture         =   "frmMaterial.frx":2E2C
         Style           =   1  'Graphical
         TabIndex        =   211
         ToolTipText     =   "Subir ítem"
         Top             =   960
         Width           =   255
      End
      Begin VB.CommandButton Command1Vp 
         Height          =   315
         Left            =   -68160
         Picture         =   "frmMaterial.frx":3136
         Style           =   1  'Graphical
         TabIndex        =   204
         ToolTipText     =   "Limpiar fórmula"
         Top             =   240
         Width           =   255
      End
      Begin VB.CommandButton Command2Vp_p 
         Height          =   315
         Left            =   -68160
         Picture         =   "frmMaterial.frx":3440
         Style           =   1  'Graphical
         TabIndex        =   207
         ToolTipText     =   "Limpiar fórmula"
         Top             =   600
         Width           =   255
      End
      Begin VB.TextBox Text2vp_p 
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
         Left            =   -73320
         Locked          =   -1  'True
         TabIndex        =   205
         Text            =   "Text2"
         Top             =   600
         Width           =   4815
      End
      Begin VB.CommandButton cmdAddPe_p 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":374A
         Style           =   1  'Graphical
         TabIndex        =   196
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   540
         Width           =   255
      End
      Begin VB.CommandButton cmdAddPe 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":3A54
         Style           =   1  'Graphical
         TabIndex        =   193
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   180
         Width           =   255
      End
      Begin VB.ComboBox Combo3Pe 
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
         Left            =   -74040
         Sorted          =   -1  'True
         TabIndex        =   198
         Text            =   "Combo3"
         Top             =   900
         Width           =   3135
      End
      Begin VB.ComboBox Combo4Pe 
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
         Left            =   -70800
         Sorted          =   -1  'True
         TabIndex        =   199
         Text            =   "Combo4"
         Top             =   900
         Width           =   1095
      End
      Begin VB.TextBox Text2Pe 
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
         Left            =   -73200
         Locked          =   -1  'True
         TabIndex        =   192
         Text            =   "Text2"
         Top             =   180
         Width           =   4815
      End
      Begin VB.TextBox Text3Pe 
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   -69600
         TabIndex        =   200
         Text            =   "Text3"
         Top             =   900
         Width           =   1212
      End
      Begin VB.CommandButton cmdUpPe 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":3D5E
         Style           =   1  'Graphical
         TabIndex        =   201
         ToolTipText     =   "Subir ítem"
         Top             =   900
         Width           =   255
      End
      Begin VB.CommandButton Command1Pe 
         Height          =   315
         Left            =   -68040
         Picture         =   "frmMaterial.frx":4068
         Style           =   1  'Graphical
         TabIndex        =   194
         ToolTipText     =   "Limpiar fórmula"
         Top             =   180
         Width           =   255
      End
      Begin VB.CommandButton Command1Pe_p 
         Height          =   315
         Left            =   -68040
         Picture         =   "frmMaterial.frx":4372
         Style           =   1  'Graphical
         TabIndex        =   197
         ToolTipText     =   "Limpiar fórmula"
         Top             =   540
         Width           =   255
      End
      Begin VB.TextBox Text2Pe_P 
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
         Left            =   -73200
         Locked          =   -1  'True
         TabIndex        =   195
         Text            =   "Text2"
         Top             =   540
         Width           =   4815
      End
      Begin VB.CommandButton cmdAddVg_p 
         Height          =   315
         Left            =   -68160
         Picture         =   "frmMaterial.frx":467C
         Style           =   1  'Graphical
         TabIndex        =   185
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   540
         Width           =   255
      End
      Begin VB.CommandButton cmdAddVg 
         Height          =   315
         Left            =   -68160
         Picture         =   "frmMaterial.frx":4986
         Style           =   1  'Graphical
         TabIndex        =   186
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   180
         Width           =   255
      End
      Begin VB.CommandButton cmdAddPo_p 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":4C90
         Style           =   1  'Graphical
         TabIndex        =   173
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   540
         Width           =   255
      End
      Begin VB.CommandButton cmdAddPo 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":4F9A
         Style           =   1  'Graphical
         TabIndex        =   174
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   180
         Width           =   255
      End
      Begin VB.CommandButton cmdAddPi_p 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":52A4
         Style           =   1  'Graphical
         TabIndex        =   161
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   540
         Width           =   255
      End
      Begin VB.CommandButton cmdAddPi 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":55AE
         Style           =   1  'Graphical
         TabIndex        =   162
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   180
         Width           =   255
      End
      Begin VB.CommandButton cmdAddMj_p 
         Height          =   315
         Left            =   -68400
         Picture         =   "frmMaterial.frx":58B8
         Style           =   1  'Graphical
         TabIndex        =   149
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   540
         Width           =   255
      End
      Begin VB.CommandButton cmdAddMj 
         Height          =   315
         Left            =   -68400
         Picture         =   "frmMaterial.frx":5BC2
         Style           =   1  'Graphical
         TabIndex        =   150
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   180
         Width           =   255
      End
      Begin VB.CommandButton cmdAddL_p 
         Height          =   315
         Left            =   -68400
         Picture         =   "frmMaterial.frx":5ECC
         Style           =   1  'Graphical
         TabIndex        =   137
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   540
         Width           =   255
      End
      Begin VB.CommandButton cmdAddL 
         Height          =   315
         Left            =   -68400
         Picture         =   "frmMaterial.frx":61D6
         Style           =   1  'Graphical
         TabIndex        =   138
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   180
         Width           =   255
      End
      Begin VB.CommandButton cmdAddBs_p 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":64E0
         Style           =   1  'Graphical
         TabIndex        =   125
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   540
         Width           =   255
      End
      Begin VB.CommandButton cmdAddBs 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":67EA
         Style           =   1  'Graphical
         TabIndex        =   126
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   180
         Width           =   255
      End
      Begin VB.CommandButton cmdAddA_p 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":6AF4
         Style           =   1  'Graphical
         TabIndex        =   113
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   540
         Width           =   255
      End
      Begin VB.CommandButton cmdAddA 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":6DFE
         Style           =   1  'Graphical
         TabIndex        =   114
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   180
         Width           =   255
      End
      Begin VB.TextBox Text2vg_p 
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
         Left            =   -73080
         Locked          =   -1  'True
         TabIndex        =   226
         Text            =   "Text2"
         Top             =   540
         Width           =   4815
      End
      Begin VB.CommandButton Command2Vg_p 
         Height          =   315
         Left            =   -67920
         Picture         =   "frmMaterial.frx":7108
         Style           =   1  'Graphical
         TabIndex        =   224
         ToolTipText     =   "Limpiar fórmula"
         Top             =   540
         Width           =   255
      End
      Begin VB.CommandButton Command1Vg 
         Height          =   315
         Left            =   -67920
         Picture         =   "frmMaterial.frx":7412
         Style           =   1  'Graphical
         TabIndex        =   222
         ToolTipText     =   "Limpiar fórmula"
         Top             =   180
         Width           =   255
      End
      Begin VB.CommandButton cmdUpVg 
         Height          =   315
         Left            =   -68160
         Picture         =   "frmMaterial.frx":771C
         Style           =   1  'Graphical
         TabIndex        =   191
         ToolTipText     =   "Subir ítem"
         Top             =   900
         Width           =   255
      End
      Begin VB.TextBox Text3vg 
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   -69480
         TabIndex        =   190
         Text            =   "Text3"
         Top             =   900
         Width           =   1212
      End
      Begin VB.TextBox Text2vg 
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
         Left            =   -73080
         Locked          =   -1  'True
         TabIndex        =   189
         Text            =   "Text2"
         Top             =   180
         Width           =   4815
      End
      Begin VB.ComboBox Combo4vg 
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
         Left            =   -70680
         Sorted          =   -1  'True
         TabIndex        =   188
         Text            =   "Combo4"
         Top             =   900
         Width           =   1095
      End
      Begin VB.ComboBox Combo3vg 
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
         Left            =   -73920
         Sorted          =   -1  'True
         TabIndex        =   187
         Text            =   "Combo3"
         Top             =   900
         Width           =   3135
      End
      Begin VB.TextBox Text2po_p 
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
         Left            =   -73200
         Locked          =   -1  'True
         TabIndex        =   182
         Text            =   "Text2"
         Top             =   540
         Width           =   4815
      End
      Begin VB.CommandButton Command1Po_p 
         Height          =   315
         Left            =   -68040
         Picture         =   "frmMaterial.frx":7A26
         Style           =   1  'Graphical
         TabIndex        =   181
         ToolTipText     =   "Limpiar fórmula"
         Top             =   540
         Width           =   255
      End
      Begin VB.CommandButton Command1Po 
         Height          =   315
         Left            =   -68040
         Picture         =   "frmMaterial.frx":7D30
         Style           =   1  'Graphical
         TabIndex        =   180
         ToolTipText     =   "Limpiar fórmula"
         Top             =   180
         Width           =   255
      End
      Begin VB.CommandButton cmdUpPo 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":803A
         Style           =   1  'Graphical
         TabIndex        =   179
         ToolTipText     =   "Subir ítem"
         Top             =   900
         Width           =   255
      End
      Begin VB.TextBox Text3po 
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   -69600
         TabIndex        =   178
         Text            =   "Text3"
         Top             =   900
         Width           =   1212
      End
      Begin VB.TextBox Text2po 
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
         Left            =   -73200
         Locked          =   -1  'True
         TabIndex        =   177
         Text            =   "Text2"
         Top             =   180
         Width           =   4815
      End
      Begin VB.ComboBox Combo4po 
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
         Left            =   -70800
         Sorted          =   -1  'True
         TabIndex        =   176
         Text            =   "Combo4"
         Top             =   900
         Width           =   1095
      End
      Begin VB.ComboBox Combo3po 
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
         Left            =   -74040
         Sorted          =   -1  'True
         TabIndex        =   175
         Text            =   "Combo3"
         Top             =   900
         Width           =   3135
      End
      Begin VB.TextBox Text2pi_p 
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
         Left            =   -73200
         Locked          =   -1  'True
         TabIndex        =   170
         Text            =   "Text2"
         Top             =   540
         Width           =   4815
      End
      Begin VB.CommandButton Command1pi_p 
         Height          =   315
         Left            =   -68040
         Picture         =   "frmMaterial.frx":8344
         Style           =   1  'Graphical
         TabIndex        =   169
         ToolTipText     =   "Limpiar fórmula"
         Top             =   540
         Width           =   255
      End
      Begin VB.CommandButton Command1pi 
         Height          =   315
         Left            =   -68040
         Picture         =   "frmMaterial.frx":864E
         Style           =   1  'Graphical
         TabIndex        =   168
         ToolTipText     =   "Limpiar fórmula"
         Top             =   180
         Width           =   255
      End
      Begin VB.CommandButton cmdUpPi 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":8958
         Style           =   1  'Graphical
         TabIndex        =   167
         ToolTipText     =   "Subir ítem"
         Top             =   900
         Width           =   255
      End
      Begin VB.TextBox Text3pi 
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   -69600
         TabIndex        =   166
         Text            =   "Text3"
         Top             =   900
         Width           =   1212
      End
      Begin VB.TextBox Text2pi 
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
         Left            =   -73200
         Locked          =   -1  'True
         TabIndex        =   165
         Text            =   "Text2"
         Top             =   180
         Width           =   4815
      End
      Begin VB.ComboBox Combo4pi 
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
         Left            =   -70800
         Sorted          =   -1  'True
         TabIndex        =   164
         Text            =   "Combo4"
         Top             =   900
         Width           =   1095
      End
      Begin VB.ComboBox Combo3pi 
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
         Left            =   -74040
         Sorted          =   -1  'True
         TabIndex        =   163
         Text            =   "Combo3"
         Top             =   900
         Width           =   3135
      End
      Begin VB.TextBox Text2mj_p 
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
         Left            =   -73320
         Locked          =   -1  'True
         TabIndex        =   158
         Text            =   "Text2"
         Top             =   540
         Width           =   4815
      End
      Begin VB.CommandButton Command1mj_p 
         Height          =   315
         Left            =   -68160
         Picture         =   "frmMaterial.frx":8C62
         Style           =   1  'Graphical
         TabIndex        =   157
         ToolTipText     =   "Limpiar fórmula"
         Top             =   540
         Width           =   255
      End
      Begin VB.CommandButton Command1mj 
         Height          =   315
         Left            =   -68160
         Picture         =   "frmMaterial.frx":8F6C
         Style           =   1  'Graphical
         TabIndex        =   156
         ToolTipText     =   "Limpiar fórmula"
         Top             =   180
         Width           =   255
      End
      Begin VB.CommandButton cmdUpMj 
         Height          =   315
         Left            =   -68400
         Picture         =   "frmMaterial.frx":9276
         Style           =   1  'Graphical
         TabIndex        =   155
         ToolTipText     =   "Subir ítem"
         Top             =   900
         Width           =   255
      End
      Begin VB.TextBox Text3mj 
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   -69720
         TabIndex        =   154
         Text            =   "Text3"
         Top             =   900
         Width           =   1212
      End
      Begin VB.TextBox Text2mj 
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
         Left            =   -73320
         Locked          =   -1  'True
         TabIndex        =   153
         Text            =   "Text2"
         Top             =   180
         Width           =   4815
      End
      Begin VB.ComboBox Combo4mj 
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
         Left            =   -70920
         Sorted          =   -1  'True
         TabIndex        =   152
         Text            =   "Combo4"
         Top             =   900
         Width           =   1095
      End
      Begin VB.ComboBox Combo3mj 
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
         Left            =   -74160
         Sorted          =   -1  'True
         TabIndex        =   151
         Text            =   "Combo3"
         Top             =   900
         Width           =   3135
      End
      Begin VB.TextBox Text2l_p 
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
         Left            =   -73320
         Locked          =   -1  'True
         TabIndex        =   146
         Text            =   "Text2"
         Top             =   540
         Width           =   4815
      End
      Begin VB.CommandButton Command1L_p 
         Height          =   315
         Left            =   -68160
         Picture         =   "frmMaterial.frx":9580
         Style           =   1  'Graphical
         TabIndex        =   145
         ToolTipText     =   "Limpiar fórmula"
         Top             =   540
         Width           =   255
      End
      Begin VB.CommandButton Command1L 
         Height          =   315
         Left            =   -68160
         Picture         =   "frmMaterial.frx":988A
         Style           =   1  'Graphical
         TabIndex        =   144
         ToolTipText     =   "Limpiar fórmula"
         Top             =   180
         Width           =   255
      End
      Begin VB.CommandButton cmdUpL 
         Height          =   315
         Left            =   -68400
         Picture         =   "frmMaterial.frx":9B94
         Style           =   1  'Graphical
         TabIndex        =   143
         ToolTipText     =   "Subir ítem"
         Top             =   900
         Width           =   255
      End
      Begin VB.TextBox Text3l 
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   -69720
         TabIndex        =   142
         Text            =   "Text3"
         Top             =   900
         Width           =   1212
      End
      Begin VB.TextBox Text2l 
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
         Left            =   -73320
         Locked          =   -1  'True
         TabIndex        =   141
         Text            =   "Text2"
         Top             =   180
         Width           =   4815
      End
      Begin VB.ComboBox Combo4l 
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
         Left            =   -70920
         Sorted          =   -1  'True
         TabIndex        =   140
         Text            =   "Combo4"
         Top             =   900
         Width           =   1095
      End
      Begin VB.ComboBox Combo3l 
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
         Left            =   -74160
         Sorted          =   -1  'True
         TabIndex        =   139
         Text            =   "Combo3"
         Top             =   900
         Width           =   3135
      End
      Begin VB.TextBox Text2bs_p 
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
         Left            =   -73200
         Locked          =   -1  'True
         TabIndex        =   134
         Text            =   "Text2"
         Top             =   540
         Width           =   4815
      End
      Begin VB.CommandButton Command1bs_p 
         Height          =   315
         Left            =   -68040
         Picture         =   "frmMaterial.frx":9E9E
         Style           =   1  'Graphical
         TabIndex        =   133
         ToolTipText     =   "Limpiar fórmula"
         Top             =   540
         Width           =   255
      End
      Begin VB.CommandButton Command1bs 
         Height          =   315
         Left            =   -68040
         Picture         =   "frmMaterial.frx":A1A8
         Style           =   1  'Graphical
         TabIndex        =   132
         ToolTipText     =   "Limpiar fórmula"
         Top             =   180
         Width           =   255
      End
      Begin VB.CommandButton cmdUpBs 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":A4B2
         Style           =   1  'Graphical
         TabIndex        =   131
         ToolTipText     =   "Subir ítem"
         Top             =   900
         Width           =   255
      End
      Begin VB.TextBox Text3bs 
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   -69600
         TabIndex        =   130
         Text            =   "Text3"
         Top             =   900
         Width           =   1212
      End
      Begin VB.TextBox Text2bs 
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
         Left            =   -73200
         Locked          =   -1  'True
         TabIndex        =   129
         Text            =   "Text2"
         Top             =   180
         Width           =   4815
      End
      Begin VB.ComboBox Combo4bs 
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
         Left            =   -70800
         Sorted          =   -1  'True
         TabIndex        =   128
         Text            =   "Combo4"
         Top             =   900
         Width           =   1095
      End
      Begin VB.ComboBox Combo3bs 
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
         Left            =   -74040
         Sorted          =   -1  'True
         TabIndex        =   127
         Text            =   "Combo3"
         Top             =   900
         Width           =   3135
      End
      Begin VB.TextBox Text2a_p 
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
         Left            =   -73200
         Locked          =   -1  'True
         TabIndex        =   122
         Text            =   "Text2"
         Top             =   540
         Width           =   4815
      End
      Begin VB.CommandButton Command1a_p 
         Height          =   315
         Left            =   -68040
         Picture         =   "frmMaterial.frx":A7BC
         Style           =   1  'Graphical
         TabIndex        =   121
         ToolTipText     =   "Limpiar fórmula"
         Top             =   540
         Width           =   255
      End
      Begin VB.CommandButton Command1a 
         Height          =   315
         Left            =   -68040
         Picture         =   "frmMaterial.frx":AAC6
         Style           =   1  'Graphical
         TabIndex        =   120
         ToolTipText     =   "Limpiar fórmula"
         Top             =   180
         Width           =   255
      End
      Begin VB.CommandButton cmdUpA 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":ADD0
         Style           =   1  'Graphical
         TabIndex        =   119
         ToolTipText     =   "Subir ítem"
         Top             =   900
         Width           =   255
      End
      Begin VB.TextBox Text3a 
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   -69600
         TabIndex        =   118
         Text            =   "Text3"
         Top             =   900
         Width           =   1212
      End
      Begin VB.TextBox Text2a 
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
         Left            =   -73200
         Locked          =   -1  'True
         TabIndex        =   117
         Text            =   "Text2"
         Top             =   180
         Width           =   4815
      End
      Begin VB.ComboBox Combo4a 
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
         Left            =   -70800
         Sorted          =   -1  'True
         TabIndex        =   116
         Text            =   "Combo4"
         Top             =   900
         Width           =   1095
      End
      Begin VB.ComboBox Combo3a 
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
         Left            =   -74040
         Sorted          =   -1  'True
         TabIndex        =   115
         Text            =   "Combo3"
         Top             =   900
         Width           =   3135
      End
      Begin VB.CommandButton cmdAddP_p 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":B0DA
         Style           =   1  'Graphical
         TabIndex        =   89
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   480
         Width           =   255
      End
      Begin VB.CommandButton cmdAddP 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":B3E4
         Style           =   1  'Graphical
         TabIndex        =   86
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   120
         Width           =   255
      End
      Begin VB.TextBox Text2p 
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
         Left            =   -73200
         Locked          =   -1  'True
         TabIndex        =   85
         Text            =   "Text2"
         Top             =   120
         Width           =   4815
      End
      Begin VB.TextBox Text2p_p 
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
         Left            =   -73200
         Locked          =   -1  'True
         TabIndex        =   88
         Text            =   "Text2"
         Top             =   480
         Width           =   4815
      End
      Begin VB.CommandButton Command1P 
         Height          =   315
         Left            =   -68040
         Picture         =   "frmMaterial.frx":B6EE
         Style           =   1  'Graphical
         TabIndex        =   87
         ToolTipText     =   "Limpiar fórmula"
         Top             =   120
         Width           =   255
      End
      Begin VB.CommandButton Command1P_p 
         Height          =   315
         Left            =   -68040
         Picture         =   "frmMaterial.frx":B9F8
         Style           =   1  'Graphical
         TabIndex        =   90
         ToolTipText     =   "Limpiar fórmula"
         Top             =   480
         Width           =   255
      End
      Begin VB.ComboBox Combo3p 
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
         Left            =   -74040
         Sorted          =   -1  'True
         TabIndex        =   91
         Text            =   "Combo3"
         Top             =   840
         Width           =   3135
      End
      Begin VB.ComboBox Combo4p 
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
         Left            =   -70800
         Sorted          =   -1  'True
         TabIndex        =   92
         Text            =   "Combo4"
         Top             =   840
         Width           =   1095
      End
      Begin VB.TextBox Text3p 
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   -69600
         TabIndex        =   93
         Text            =   "Text3"
         Top             =   840
         Width           =   1212
      End
      Begin VB.CommandButton cmdUpP 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":BD02
         Style           =   1  'Graphical
         TabIndex        =   94
         ToolTipText     =   "Subir ítem"
         Top             =   840
         Width           =   255
      End
      Begin VB.CommandButton cmdAddD_p 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":C00C
         Style           =   1  'Graphical
         TabIndex        =   79
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   480
         Width           =   255
      End
      Begin VB.CommandButton cmdAddD 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":C316
         Style           =   1  'Graphical
         TabIndex        =   76
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   120
         Width           =   255
      End
      Begin VB.TextBox Text2d 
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
         Left            =   -73200
         Locked          =   -1  'True
         TabIndex        =   75
         Text            =   "Text2"
         Top             =   120
         Width           =   4815
      End
      Begin VB.TextBox Text2d_p 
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
         Left            =   -73200
         Locked          =   -1  'True
         TabIndex        =   78
         Text            =   "Text2"
         Top             =   480
         Width           =   4815
      End
      Begin VB.CommandButton Command1d 
         Height          =   315
         Left            =   -68040
         Picture         =   "frmMaterial.frx":C620
         Style           =   1  'Graphical
         TabIndex        =   77
         ToolTipText     =   "Limpiar fórmula"
         Top             =   120
         Width           =   255
      End
      Begin VB.CommandButton Command1d_p 
         Height          =   315
         Left            =   -68040
         Picture         =   "frmMaterial.frx":C92A
         Style           =   1  'Graphical
         TabIndex        =   80
         ToolTipText     =   "Limpiar fórmula"
         Top             =   480
         Width           =   255
      End
      Begin VB.ComboBox Combo3d 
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
         Left            =   -74040
         Sorted          =   -1  'True
         TabIndex        =   81
         Text            =   "Combo3"
         Top             =   840
         Width           =   3135
      End
      Begin VB.ComboBox Combo4d 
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
         Left            =   -70800
         Sorted          =   -1  'True
         TabIndex        =   82
         Text            =   "Combo4"
         Top             =   840
         Width           =   1095
      End
      Begin VB.TextBox Text3d 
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   -69600
         TabIndex        =   83
         Text            =   "Text3"
         Top             =   840
         Width           =   1212
      End
      Begin VB.CommandButton cmdUpD 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":CC34
         Style           =   1  'Graphical
         TabIndex        =   84
         ToolTipText     =   "Subir ítem"
         Top             =   840
         Width           =   255
      End
      Begin VB.CommandButton cmdAddB 
         Height          =   315
         Left            =   -68400
         Picture         =   "frmMaterial.frx":CF3E
         Style           =   1  'Graphical
         TabIndex        =   69
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   240
         Width           =   255
      End
      Begin VB.CommandButton Command1B 
         Height          =   315
         Left            =   -68160
         Picture         =   "frmMaterial.frx":D248
         Style           =   1  'Graphical
         TabIndex        =   70
         ToolTipText     =   "Limpiar fórmula"
         Top             =   240
         Width           =   255
      End
      Begin VB.CommandButton cmdUpB 
         Height          =   315
         Left            =   -68400
         Picture         =   "frmMaterial.frx":D552
         Style           =   1  'Graphical
         TabIndex        =   74
         ToolTipText     =   "Subir ítem"
         Top             =   720
         Width           =   255
      End
      Begin VB.TextBox Text3b 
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   -69720
         TabIndex        =   73
         Text            =   "Text3"
         Top             =   720
         Width           =   1212
      End
      Begin VB.TextBox Text2b 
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
         Left            =   -74160
         Locked          =   -1  'True
         TabIndex        =   68
         Text            =   "Text2"
         Top             =   240
         Width           =   5655
      End
      Begin VB.ComboBox Combo4b 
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
         Left            =   -70920
         Sorted          =   -1  'True
         TabIndex        =   72
         Text            =   "Combo4"
         Top             =   720
         Width           =   1095
      End
      Begin VB.ComboBox Combo3b 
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
         Left            =   -74160
         Sorted          =   -1  'True
         TabIndex        =   71
         Text            =   "Combo3"
         Top             =   720
         Width           =   3135
      End
      Begin VB.CommandButton cmdUpMn 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":D85C
         Style           =   1  'Graphical
         TabIndex        =   67
         ToolTipText     =   "Subir ítem"
         Top             =   840
         Width           =   255
      End
      Begin VB.TextBox Text3mn 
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   -69600
         TabIndex        =   66
         Text            =   "Text3"
         Top             =   840
         Width           =   1212
      End
      Begin VB.ComboBox Combo4mn 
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
         Left            =   -70800
         Sorted          =   -1  'True
         TabIndex        =   65
         Text            =   "Combo4"
         Top             =   840
         Width           =   1095
      End
      Begin VB.ComboBox Combo3mn 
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
         Left            =   -74040
         Sorted          =   -1  'True
         TabIndex        =   64
         Text            =   "Combo3"
         Top             =   840
         Width           =   3135
      End
      Begin VB.CommandButton cmdAddmn_p 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":DB66
         Style           =   1  'Graphical
         TabIndex        =   62
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   480
         Width           =   255
      End
      Begin VB.CommandButton cmdAddmn 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":DE70
         Style           =   1  'Graphical
         TabIndex        =   59
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   120
         Width           =   255
      End
      Begin VB.CommandButton Command1mn_p 
         Height          =   315
         Left            =   -68040
         Picture         =   "frmMaterial.frx":E17A
         Style           =   1  'Graphical
         TabIndex        =   63
         ToolTipText     =   "Limpiar fórmula"
         Top             =   480
         Width           =   255
      End
      Begin VB.CommandButton Command1mn 
         Height          =   315
         Left            =   -68040
         Picture         =   "frmMaterial.frx":E484
         Style           =   1  'Graphical
         TabIndex        =   60
         ToolTipText     =   "Limpiar fórmula"
         Top             =   120
         Width           =   255
      End
      Begin VB.TextBox Text2mn_p 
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
         Left            =   -73200
         Locked          =   -1  'True
         TabIndex        =   61
         Text            =   "Text2"
         Top             =   480
         Width           =   4815
      End
      Begin VB.TextBox Text2mn 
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
         Left            =   -73200
         Locked          =   -1  'True
         TabIndex        =   58
         Text            =   "Text2"
         Top             =   120
         Width           =   4815
      End
      Begin VB.CommandButton cmdAddv_p 
         Height          =   315
         Left            =   -68400
         Picture         =   "frmMaterial.frx":E78E
         Style           =   1  'Graphical
         TabIndex        =   52
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   480
         Width           =   255
      End
      Begin VB.CommandButton cmdAddV 
         Height          =   315
         Left            =   -68400
         Picture         =   "frmMaterial.frx":EA98
         Style           =   1  'Graphical
         TabIndex        =   49
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   120
         Width           =   255
      End
      Begin VB.ComboBox Combo3v 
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
         Left            =   -74160
         Sorted          =   -1  'True
         TabIndex        =   54
         Text            =   "Combo3"
         Top             =   840
         Width           =   3135
      End
      Begin VB.ComboBox Combo4v 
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
         Left            =   -70920
         Sorted          =   -1  'True
         TabIndex        =   55
         Text            =   "Combo4"
         Top             =   840
         Width           =   1095
      End
      Begin VB.TextBox Text2v 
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
         Left            =   -73320
         Locked          =   -1  'True
         TabIndex        =   48
         Text            =   "Text2"
         Top             =   120
         Width           =   4815
      End
      Begin VB.TextBox Text3v 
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   -69720
         TabIndex        =   56
         Text            =   "Text3"
         Top             =   840
         Width           =   1212
      End
      Begin VB.CommandButton cmdUpV 
         Height          =   315
         Left            =   -68400
         Picture         =   "frmMaterial.frx":EDA2
         Style           =   1  'Graphical
         TabIndex        =   57
         ToolTipText     =   "Subir ítem"
         Top             =   840
         Width           =   255
      End
      Begin VB.CommandButton Command1v 
         Height          =   315
         Left            =   -68160
         Picture         =   "frmMaterial.frx":F0AC
         Style           =   1  'Graphical
         TabIndex        =   50
         ToolTipText     =   "Limpiar fórmula"
         Top             =   120
         Width           =   255
      End
      Begin VB.CommandButton Command1v_p 
         Height          =   315
         Left            =   -68160
         Picture         =   "frmMaterial.frx":F3B6
         Style           =   1  'Graphical
         TabIndex        =   53
         ToolTipText     =   "Limpiar fórmula"
         Top             =   480
         Width           =   255
      End
      Begin VB.TextBox Text2v_p 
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
         Left            =   -73320
         Locked          =   -1  'True
         TabIndex        =   51
         Text            =   "Text2"
         Top             =   480
         Width           =   4815
      End
      Begin VB.CommandButton cmdAddcr_p 
         Height          =   315
         Left            =   -68400
         Picture         =   "frmMaterial.frx":F6C0
         Style           =   1  'Graphical
         TabIndex        =   42
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   480
         Width           =   255
      End
      Begin VB.CommandButton cmdAddcr 
         Height          =   315
         Left            =   -68400
         Picture         =   "frmMaterial.frx":F9CA
         Style           =   1  'Graphical
         TabIndex        =   39
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   120
         Width           =   255
      End
      Begin VB.ComboBox Combo3cr 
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
         Left            =   -74160
         Sorted          =   -1  'True
         TabIndex        =   44
         Text            =   "Combo3"
         Top             =   840
         Width           =   3135
      End
      Begin VB.ComboBox Combo4cr 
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
         Left            =   -70920
         Sorted          =   -1  'True
         TabIndex        =   45
         Text            =   "Combo4"
         Top             =   840
         Width           =   1095
      End
      Begin VB.TextBox Text2cr 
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
         Left            =   -73320
         Locked          =   -1  'True
         TabIndex        =   38
         Text            =   "Text2"
         Top             =   120
         Width           =   4815
      End
      Begin VB.TextBox Text3cr 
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   -69720
         TabIndex        =   46
         Text            =   "Text3"
         Top             =   840
         Width           =   1212
      End
      Begin VB.CommandButton cmdUpCr 
         Height          =   315
         Left            =   -68400
         Picture         =   "frmMaterial.frx":FCD4
         Style           =   1  'Graphical
         TabIndex        =   47
         ToolTipText     =   "Subir ítem"
         Top             =   840
         Width           =   255
      End
      Begin VB.CommandButton Command1cr 
         Height          =   315
         Left            =   -68160
         Picture         =   "frmMaterial.frx":FFDE
         Style           =   1  'Graphical
         TabIndex        =   40
         ToolTipText     =   "Limpiar fórmula"
         Top             =   120
         Width           =   255
      End
      Begin VB.CommandButton Command1cr_p 
         Height          =   315
         Left            =   -68160
         Picture         =   "frmMaterial.frx":102E8
         Style           =   1  'Graphical
         TabIndex        =   43
         ToolTipText     =   "Limpiar fórmula"
         Top             =   480
         Width           =   255
      End
      Begin VB.TextBox Text2cr_p 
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
         Left            =   -73320
         Locked          =   -1  'True
         TabIndex        =   41
         Text            =   "Text2"
         Top             =   480
         Width           =   4815
      End
      Begin VB.CommandButton cmdAddtm_p 
         Height          =   315
         Left            =   -68400
         Picture         =   "frmMaterial.frx":105F2
         Style           =   1  'Graphical
         TabIndex        =   32
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   480
         Width           =   255
      End
      Begin VB.CommandButton cmdAddTm 
         Height          =   315
         Left            =   -68400
         Picture         =   "frmMaterial.frx":108FC
         Style           =   1  'Graphical
         TabIndex        =   29
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   120
         Width           =   255
      End
      Begin VB.TextBox Text2tm_p 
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
         Left            =   -73320
         Locked          =   -1  'True
         TabIndex        =   31
         Text            =   "Text2"
         Top             =   480
         Width           =   4815
      End
      Begin VB.CommandButton Command1tm_p 
         Height          =   315
         Left            =   -68160
         Picture         =   "frmMaterial.frx":10C06
         Style           =   1  'Graphical
         TabIndex        =   33
         ToolTipText     =   "Limpiar fórmula"
         Top             =   480
         Width           =   255
      End
      Begin VB.CommandButton cmdAddc_p 
         Height          =   315
         Left            =   -68520
         Picture         =   "frmMaterial.frx":10F10
         Style           =   1  'Graphical
         TabIndex        =   22
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   480
         Width           =   255
      End
      Begin VB.CommandButton Command1c_p 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":1121A
         Style           =   1  'Graphical
         TabIndex        =   23
         ToolTipText     =   "Limpiar fórmula"
         Top             =   480
         Width           =   255
      End
      Begin VB.TextBox Text2c_p 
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
         Left            =   -73440
         Locked          =   -1  'True
         TabIndex        =   21
         Text            =   "Text2"
         Top             =   480
         Width           =   4815
      End
      Begin VB.CommandButton Command1tm 
         Height          =   315
         Left            =   -68160
         Picture         =   "frmMaterial.frx":11524
         Style           =   1  'Graphical
         TabIndex        =   30
         ToolTipText     =   "Limpiar fórmula"
         Top             =   120
         Width           =   255
      End
      Begin VB.CommandButton cmdUpTm 
         Height          =   315
         Left            =   -68400
         Picture         =   "frmMaterial.frx":1182E
         Style           =   1  'Graphical
         TabIndex        =   37
         ToolTipText     =   "Subir ítem"
         Top             =   840
         Width           =   255
      End
      Begin VB.TextBox Text3tm 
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   -69720
         TabIndex        =   36
         Text            =   "Text3"
         Top             =   840
         Width           =   1212
      End
      Begin VB.TextBox Text2tm 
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
         Left            =   -73320
         Locked          =   -1  'True
         TabIndex        =   28
         Text            =   "Text2"
         Top             =   120
         Width           =   4815
      End
      Begin VB.ComboBox Combo4tm 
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
         Left            =   -70920
         Sorted          =   -1  'True
         TabIndex        =   35
         Text            =   "Combo4"
         Top             =   840
         Width           =   1095
      End
      Begin VB.ComboBox Combo3tm 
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
         Left            =   -74160
         Sorted          =   -1  'True
         TabIndex        =   34
         Text            =   "Combo3"
         Top             =   840
         Width           =   3135
      End
      Begin VB.CommandButton cmdAddC 
         Height          =   315
         Left            =   -68520
         Picture         =   "frmMaterial.frx":11B38
         Style           =   1  'Graphical
         TabIndex        =   19
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   120
         Width           =   255
      End
      Begin VB.CommandButton cmdAdd 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":11E42
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   240
         Width           =   255
      End
      Begin VB.ComboBox Combo3c 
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
         Left            =   -74280
         Sorted          =   -1  'True
         TabIndex        =   24
         Text            =   "Combo3"
         Top             =   840
         Width           =   3135
      End
      Begin VB.ComboBox Combo4c 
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
         Left            =   -71040
         Sorted          =   -1  'True
         TabIndex        =   25
         Text            =   "Combo4"
         Top             =   840
         Width           =   1095
      End
      Begin VB.TextBox Text2c 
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
         Left            =   -73440
         Locked          =   -1  'True
         TabIndex        =   18
         Text            =   "Text2"
         Top             =   120
         Width           =   4815
      End
      Begin VB.TextBox Text3c 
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   -69840
         TabIndex        =   26
         Text            =   "Text3"
         Top             =   840
         Width           =   1212
      End
      Begin VB.CommandButton cmdUpC 
         Height          =   315
         Left            =   -68520
         Picture         =   "frmMaterial.frx":1214C
         Style           =   1  'Graphical
         TabIndex        =   27
         ToolTipText     =   "Subir ítem"
         Top             =   840
         Width           =   255
      End
      Begin VB.CommandButton Command1c 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":12456
         Style           =   1  'Graphical
         TabIndex        =   20
         ToolTipText     =   "Limpiar fórmula"
         Top             =   120
         Width           =   255
      End
      Begin VB.CommandButton cmdAddM 
         Height          =   315
         Left            =   -68400
         Picture         =   "frmMaterial.frx":12760
         Style           =   1  'Graphical
         TabIndex        =   12
         ToolTipText     =   "Agregar ítem a la fórmula"
         Top             =   180
         Width           =   255
      End
      Begin VB.CommandButton Command1m 
         Height          =   315
         Left            =   -68160
         Picture         =   "frmMaterial.frx":12A6A
         Style           =   1  'Graphical
         TabIndex        =   13
         ToolTipText     =   "Limpiar fórmula"
         Top             =   180
         Width           =   255
      End
      Begin VB.CommandButton cmdUpM 
         Height          =   315
         Left            =   -68400
         Picture         =   "frmMaterial.frx":12D74
         Style           =   1  'Graphical
         TabIndex        =   17
         ToolTipText     =   "Subir ítem"
         Top             =   660
         Width           =   255
      End
      Begin VB.TextBox Text3m 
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   -69720
         TabIndex        =   16
         Text            =   "Text3"
         Top             =   660
         Width           =   1212
      End
      Begin VB.TextBox Text2m 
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
         Left            =   -74160
         Locked          =   -1  'True
         TabIndex        =   11
         Text            =   "Text2"
         Top             =   180
         Width           =   5655
      End
      Begin VB.ComboBox Combo4m 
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
         Left            =   -70920
         Sorted          =   -1  'True
         TabIndex        =   15
         Text            =   "Combo4"
         Top             =   660
         Width           =   1095
      End
      Begin VB.ComboBox Combo3m 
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
         Left            =   -74160
         Sorted          =   -1  'True
         TabIndex        =   14
         Text            =   "Combo3"
         Top             =   660
         Width           =   3135
      End
      Begin VB.ComboBox Combo3 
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
         Left            =   -74040
         Sorted          =   -1  'True
         TabIndex        =   7
         Text            =   "Combo3"
         Top             =   720
         Width           =   3135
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
         Left            =   -70800
         Sorted          =   -1  'True
         TabIndex        =   8
         Text            =   "Combo4"
         Top             =   720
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   -74040
         Locked          =   -1  'True
         TabIndex        =   4
         Text            =   "Text2"
         Top             =   300
         Width           =   5655
      End
      Begin VB.TextBox Text3 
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   -69600
         TabIndex        =   9
         Text            =   "Text3"
         Top             =   720
         Width           =   1212
      End
      Begin VB.CommandButton cmdUp 
         Height          =   315
         Left            =   -68280
         Picture         =   "frmMaterial.frx":1307E
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Subir ítem"
         Top             =   720
         Width           =   255
      End
      Begin VB.CommandButton Command1 
         Height          =   315
         Left            =   -68040
         Picture         =   "frmMaterial.frx":13388
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "Limpiar fórmula"
         Top             =   240
         Width           =   255
      End
      Begin VB.Label Label39 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. pcio."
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
         Left            =   -74280
         TabIndex        =   236
         Top             =   600
         Width           =   780
      End
      Begin VB.Label Label38 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. cant."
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
         Left            =   -74280
         TabIndex        =   235
         Top             =   240
         Width           =   795
      End
      Begin VB.Label Label37 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. cant."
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
         Left            =   -74160
         TabIndex        =   234
         Top             =   240
         Width           =   795
      End
      Begin VB.Label Label36 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. pcio."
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
         Left            =   -74160
         TabIndex        =   233
         Top             =   600
         Width           =   780
      End
      Begin VB.Label Label35 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. cant."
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
         Left            =   -74040
         TabIndex        =   232
         Top             =   180
         Width           =   795
      End
      Begin VB.Label Label34 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. pcio."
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
         Left            =   -74040
         TabIndex        =   231
         Top             =   540
         Width           =   780
      End
      Begin VB.Label Label33 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. pcio."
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
         Left            =   -73920
         TabIndex        =   230
         Top             =   540
         Width           =   780
      End
      Begin VB.Label Label32 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. cant."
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
         Left            =   -73920
         TabIndex        =   228
         Top             =   180
         Width           =   795
      End
      Begin VB.Label Label31 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. pcio."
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
         Left            =   -74040
         TabIndex        =   184
         Top             =   540
         Width           =   780
      End
      Begin VB.Label Label30 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. cant."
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
         Left            =   -74040
         TabIndex        =   183
         Top             =   180
         Width           =   795
      End
      Begin VB.Label Label29 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. pcio."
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
         Left            =   -74040
         TabIndex        =   172
         Top             =   540
         Width           =   780
      End
      Begin VB.Label Label28 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. cant."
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
         Left            =   -74040
         TabIndex        =   171
         Top             =   180
         Width           =   795
      End
      Begin VB.Label Label27 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. pcio."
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
         Left            =   -74160
         TabIndex        =   160
         Top             =   540
         Width           =   780
      End
      Begin VB.Label Label26 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. cant."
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
         Left            =   -74160
         TabIndex        =   159
         Top             =   180
         Width           =   795
      End
      Begin VB.Label Label25 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. pcio."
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
         Left            =   -74160
         TabIndex        =   148
         Top             =   540
         Width           =   780
      End
      Begin VB.Label Label24 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. cant."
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
         Left            =   -74160
         TabIndex        =   147
         Top             =   180
         Width           =   795
      End
      Begin VB.Label Label23 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. pcio."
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
         Left            =   -74040
         TabIndex        =   136
         Top             =   540
         Width           =   780
      End
      Begin VB.Label Label22 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. cant."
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
         Left            =   -74040
         TabIndex        =   135
         Top             =   180
         Width           =   795
      End
      Begin VB.Label Label21 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. pcio."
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
         Left            =   -74040
         TabIndex        =   124
         Top             =   540
         Width           =   780
      End
      Begin VB.Label Label20 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. cant."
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
         Left            =   -74040
         TabIndex        =   123
         Top             =   180
         Width           =   795
      End
      Begin VB.Label Label19 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. cant."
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
         Left            =   -74040
         TabIndex        =   112
         Top             =   120
         Width           =   795
      End
      Begin VB.Label Label18 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. pcio."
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
         Left            =   -74040
         TabIndex        =   111
         Top             =   480
         Width           =   780
      End
      Begin VB.Label Label17 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. cant."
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
         Left            =   -74040
         TabIndex        =   110
         Top             =   120
         Width           =   795
      End
      Begin VB.Label Label16 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. pcio."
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
         Left            =   -74040
         TabIndex        =   109
         Top             =   480
         Width           =   780
      End
      Begin VB.Label Label15 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. pcio."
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
         Left            =   -74040
         TabIndex        =   108
         Top             =   480
         Width           =   780
      End
      Begin VB.Label Label14 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. cant."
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
         Left            =   -74040
         TabIndex        =   107
         Top             =   120
         Width           =   795
      End
      Begin VB.Label Label13 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. cant."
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
         Left            =   -74160
         TabIndex        =   106
         Top             =   120
         Width           =   795
      End
      Begin VB.Label Label12 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. pcio."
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
         Left            =   -74160
         TabIndex        =   105
         Top             =   480
         Width           =   780
      End
      Begin VB.Label Label11 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. cant."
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
         Left            =   -74160
         TabIndex        =   104
         Top             =   120
         Width           =   795
      End
      Begin VB.Label Label10 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. pcio."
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
         Left            =   -74160
         TabIndex        =   103
         Top             =   480
         Width           =   780
      End
      Begin VB.Label Label9 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. pcio."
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
         Left            =   -74160
         TabIndex        =   102
         Top             =   480
         Width           =   780
      End
      Begin VB.Label Label8 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. cant."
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
         Left            =   -74160
         TabIndex        =   101
         Top             =   120
         Width           =   795
      End
      Begin VB.Label Label7 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. cant."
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
         Left            =   -74280
         TabIndex        =   100
         Top             =   120
         Width           =   795
      End
      Begin VB.Label Label6 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fórm. pcio."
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
         Left            =   -74280
         TabIndex        =   99
         Top             =   480
         Width           =   780
      End
   End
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
      Left            =   6720
      MaxLength       =   50
      TabIndex        =   3
      Text            =   "Text4"
      Top             =   1440
      Width           =   1335
   End
   Begin VB.CommandButton cmdImp 
      Caption         =   "&Imprimir"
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
      Left            =   5048
      Picture         =   "frmMaterial.frx":13692
      Style           =   1  'Graphical
      TabIndex        =   229
      ToolTipText     =   "Imprimir el cómputo"
      Top             =   5160
      Width           =   855
   End
   Begin VB.CommandButton cmdElim 
      Caption         =   "&Borrar"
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
      Left            =   4208
      Picture         =   "frmMaterial.frx":13F5C
      Style           =   1  'Graphical
      TabIndex        =   227
      ToolTipText     =   "Borrar el cómputo del artículo"
      Top             =   5160
      Width           =   855
   End
   Begin VB.CommandButton cmdCancel 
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
      Height          =   615
      Left            =   3368
      MaskColor       =   &H00FFFFFF&
      Picture         =   "frmMaterial.frx":14266
      Style           =   1  'Graphical
      TabIndex        =   225
      ToolTipText     =   "Cancelar las modificaciones"
      Top             =   5160
      Width           =   855
   End
   Begin VB.CommandButton cmdGuard 
      Caption         =   "&Grabar"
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
      Left            =   2528
      MaskColor       =   &H00FFFFFF&
      Picture         =   "frmMaterial.frx":14570
      Style           =   1  'Graphical
      TabIndex        =   223
      ToolTipText     =   "Guardar los cambios"
      Top             =   5160
      Width           =   855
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
      Left            =   5520
      Sorted          =   -1  'True
      TabIndex        =   2
      Text            =   "Combo2"
      Top             =   1440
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
      Left            =   240
      MaxLength       =   50
      TabIndex        =   1
      Text            =   "Text1"
      Top             =   1440
      Width           =   5175
   End
   Begin VB.ComboBox Combo1 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   1320
      Sorted          =   -1  'True
      TabIndex        =   0
      Text            =   "Combo1"
      Top             =   240
      Width           =   6135
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Fórmulas para cómputo de costos"
      Height          =   255
      Left            =   120
      TabIndex        =   98
      Top             =   2160
      Width           =   8025
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00FFFFFF&
      X1              =   8040
      X2              =   240
      Y1              =   840
      Y2              =   840
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      X1              =   8040
      X2              =   240
      Y1              =   855
      Y2              =   855
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   $"frmMaterial.frx":149B2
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
      TabIndex        =   96
      Top             =   1200
      Width           =   7290
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Código"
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
      Height          =   195
      Left            =   720
      TabIndex        =   95
      Top             =   240
      Width           =   495
   End
End
Attribute VB_Name = "frmMaterial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim tMat As Recordset
Dim tUni As Recordset
Dim tIt As Recordset

Dim fla As String * 1

Dim Permiso As String
Private Sub Alta()
    SSTab1.Enabled = True
    cmdGuard.Enabled = True
    cmdCancel.Enabled = True
    cmdElim.Enabled = False
    Combo1.Enabled = False
    Combo1.Text = "(nuevo)"
    '-----------------------------------------------------
    LimpiarFormulas
    Text1.SetFocus '<<<
End Sub

Private Sub LimpiarFormulas()
    Text2.Text = "": Text3.Text = ""
    Combo3.Text = "": Combo3.Tag = ""
    Combo4.Text = "": Combo4.Tag = ""
    
    Text2m.Text = "": Text3m.Text = ""
    Combo3m.Text = "": Combo3m.Tag = ""
    Combo4m.Text = "": Combo4m.Tag = ""
    
    Text2c.Text = "": Text3c.Text = ""
    Combo3c.Text = "": Combo3c.Tag = ""
    Combo4c.Text = "": Combo4c.Tag = ""
    Text2c_p.Text = ""
    
    Text2tm.Text = "": Text3tm.Text = ""
    Combo3tm.Text = "": Combo3tm.Tag = ""
    Combo4tm.Text = "": Combo4tm.Tag = ""
    Text2tm_p.Text = ""
    
    Text2cr.Text = "": Text3cr.Text = ""
    Combo3cr.Text = "": Combo3cr.Tag = ""
    Combo4cr.Text = "": Combo4cr.Tag = ""
    Text2cr_p.Text = ""
    
    Text2v.Text = "": Text3v.Text = ""
    Combo3v.Text = "": Combo3v.Tag = ""
    Combo4v.Text = "": Combo4v.Tag = ""
    Text2v_p.Text = ""
    
    Text2mn.Text = "": Text3mn.Text = ""
    Combo3mn.Text = "": Combo3mn.Tag = ""
    Combo4mn.Text = "": Combo4mn.Tag = ""
    Text2mn_p.Text = ""
    
    Text2b.Text = "": Text3b.Text = ""
    Combo3b.Text = "": Combo3b.Tag = ""
    Combo4b.Text = "": Combo4b.Tag = ""

    Text2d.Text = "": Text3d.Text = ""
    Combo3d.Text = "": Combo3d.Tag = ""
    Combo4d.Text = "": Combo4d.Tag = ""
    Text2d_p.Text = ""

    Text2p.Text = "": Text3p.Text = ""
    Combo3p.Text = "": Combo3p.Tag = ""
    Combo4p.Text = "": Combo4p.Tag = ""
    Text2p_p.Text = ""

    Text2a.Text = "": Text3a.Text = ""
    Combo3a.Text = "": Combo3a.Tag = ""
    Combo4a.Text = "": Combo4a.Tag = ""
    Text2a_p.Text = ""

    Text2bs.Text = "": Text3bs.Text = ""
    Combo3bs.Text = "": Combo3bs.Tag = ""
    Combo4bs.Text = "": Combo4bs.Tag = ""
    Text2bs_p.Text = ""

    Text2l.Text = "": Text3l.Text = ""
    Combo3l.Text = "": Combo3l.Tag = ""
    Combo4l.Text = "": Combo4l.Tag = ""
    Text2l_p.Text = ""

    Text2mj.Text = "": Text3mj.Text = ""
    Combo3mj.Text = "": Combo3mj.Tag = ""
    Combo4mj.Text = "": Combo4mj.Tag = ""
    Text2mj_p.Text = ""

    Text2pi.Text = "": Text3pi.Text = ""
    Combo3pi.Text = "": Combo3pi.Tag = ""
    Combo4pi.Text = "": Combo4pi.Tag = ""
    Text2pi_p.Text = ""

    Text2po.Text = "": Text3po.Text = ""
    Combo3po.Text = "": Combo3po.Tag = ""
    Combo4po.Text = "": Combo4po.Tag = ""
    Text2po_p.Text = ""

    Text2vg.Text = "": Text3vg.Text = ""
    Combo3vg.Text = "": Combo3vg.Tag = ""
    Combo4vg.Text = "": Combo4vg.Tag = ""
    Text2vg_p.Text = ""

    Text2Pe.Text = "": Text3Pe.Text = ""
    Combo3Pe.Text = "": Combo3Pe.Tag = ""
    Combo4Pe.Text = "": Combo4Pe.Tag = ""
    Text2Pe_P.Text = ""

    Text2vp.Text = "": Text3vp.Text = ""
    Combo3vp.Text = "": Combo3vp.Tag = ""
    Combo4vp.Text = "": Combo4vp.Tag = ""
    Text2vp_p.Text = ""

    Text2he.Text = "": Text3he.Text = ""
    Combo3he.Text = "": Combo3he.Tag = ""
    Combo4he.Text = "": Combo4he.Tag = ""
    Text2he_p.Text = ""

    Text2T9.Text = "": Text3T9.Text = ""
    Combo3T9.Text = "": Combo3T9.Tag = ""
    Combo4T9.Text = "": Combo4T9.Tag = ""
    
    Text2T10.Text = "": Text3T10.Text = ""
    Combo3T10.Text = "": Combo3T10.Tag = ""
    Combo4T10.Text = "": Combo4T10.Tag = ""

End Sub

Private Sub VerifInteg()
    'Verifico integridad referencial
    'Me fijo que no borre un material que conforma la
    'composición de otro
    
    strSQL = "SELECT Articulos_Insumos.Material FROM Articulos_Insumos " _
            & "WHERE Articulos_Insumos.Material = " & Combo1.Tag _
            & " UNION SELECT Articulos_Insumos_Ult.Material " _
            & "FROM Articulos_Insumos_Ult " _
            & "WHERE Articulos_Insumos_Ult.Material = " & Combo1.Tag

    Set vir = DB.OpenRecordset(strSQL, dbOpenSnapshot)
    If Not vir.EOF Then
        MsgBox "El material forma parte de algún artículo. No puede eliminarse", vbCritical
        EncontroVal = 1
    End If
End Sub

Private Sub cmdAdd_Click()
    Combo3.SetFocus
End Sub

Private Sub cmdAddA_Click()
    fla = "C"
    Combo3a.SetFocus
End Sub

Private Sub cmdAddA_p_Click()
    fla = "P"
    Combo3a.SetFocus
End Sub

Private Sub cmdAddB_Click()
    fla = "C"
    Combo3b.SetFocus
End Sub


Private Sub cmdAddBs_Click()
    fla = "C"
    Combo3bs.SetFocus
End Sub


Private Sub cmdAddBs_p_Click()
    fla = "P"
    Combo3bs.SetFocus
End Sub

Private Sub cmdAddC_Click()
    fla = "C"
    Combo3c.SetFocus
End Sub

Private Sub cmdAddc_p_Click()
    fla = "P"
    Combo3c.SetFocus
End Sub

Private Sub cmdAddcr_Click()
    fla = "C"
    Combo3cr.SetFocus
End Sub

Private Sub cmdAddcr_p_Click()
    fla = "P"
    Combo3cr.SetFocus
End Sub


Private Sub cmdAddD_Click()
    fla = "C"
    Combo3d.SetFocus
End Sub

Private Sub cmdAddD_p_Click()
    fla = "P"
    Combo3d.SetFocus
End Sub

Private Sub cmdAddHe_Click()
    fla = "C"
    Combo3he.SetFocus
End Sub

Private Sub cmdAddHe_p_Click()
    fla = "P"
    Combo3he.SetFocus
End Sub

Private Sub cmdAddL_Click()
    fla = "C"
    Combo3l.SetFocus
End Sub

Private Sub cmdAddL_p_Click()
    fla = "P"
    Combo3l.SetFocus
End Sub

Private Sub cmdAddM_Click()
    Combo3m.SetFocus
End Sub


Private Sub cmdAddMj_Click()
    fla = "C"
    Combo3mj.SetFocus

End Sub


Private Sub cmdAddMj_p_Click()
    fla = "P"
    Combo3mj.SetFocus
End Sub

Private Sub cmdAddmn_Click()
    fla = "C"
    Combo3mn.SetFocus
End Sub

Private Sub cmdAddmn_p_Click()
    fla = "P"
    Combo3mn.SetFocus
End Sub

Private Sub cmdAddP_Click()
    fla = "C"
    Combo3p.SetFocus
End Sub

Private Sub cmdAddP_p_Click()
    fla = "P"
    Combo3p.SetFocus
End Sub

Private Sub cmdAddPe_Click()
    fla = "C"
    Combo3Pe.SetFocus
End Sub

Private Sub cmdAddPe_p_Click()
    Select Case fla
    Case "C"
        If Combo3Pe.Text <> "" Then
            If Text2Pe <> "" Then
                Text2Pe = Text2Pe & " " & Combo3Pe.Text
            Else
                Text2Pe = Combo3Pe.Text
            End If
        End If
        If Combo4Pe.Text <> "" Then
            If Text2Pe <> "" Then
                Text2Pe = Text2Pe & " " & Combo4Pe.Text
            Else
                Text2Pe = Combo4Pe.Text
            End If
        End If
        If Text3Pe.Text <> "" Then
            If Text2Pe <> "" Then
                Text2Pe = Text2Pe & " " & Text3Pe.Text
            Else
                Text2Pe = Text3Pe.Text
            End If
        End If
        Combo3Pe.Text = "": Combo3Pe.Tag = ""
        Combo4Pe.Text = "": Combo4Pe.Tag = ""
        Text3Pe.Text = ""
        If cmdAddPe.Enabled = True Then cmdAddPe.SetFocus
    Case "P"
        If Combo3Pe.Text <> "" Then
            If Text2Pe_P <> "" Then
                Text2Pe_P = Text2Pe_P & " " & Combo3Pe.Text
            Else
                Text2Pe_P = Combo3Pe.Text
            End If
        End If
        If Combo4Pe.Text <> "" Then
            If Text2Pe_P <> "" Then
                Text2Pe_P = Text2Pe_P & " " & Combo4Pe.Text
            Else
                Text2Pe_P = Combo4Pe.Text
            End If
        End If
        If Text3Pe.Text <> "" Then
            If Text2Pe_P <> "" Then
                Text2Pe_P = Text2Pe_P & " " & Text3Pe.Text
            Else
                Text2Pe_P = Text3Pe.Text
            End If
        End If
        Combo3Pe.Text = "": Combo3Pe.Tag = ""
        Combo4Pe.Text = "": Combo4Pe.Tag = ""
        Text3Pe.Text = ""
        If cmdAddPe_p.Enabled = True Then cmdAddPe_p.SetFocus
    End Select
    fla = ""
End Sub

Private Sub cmdAddPi_Click()
    fla = "C"
    Combo3pi.SetFocus
End Sub

Private Sub cmdAddPi_p_Click()
    fla = "P"
    Combo3pi.SetFocus
End Sub

Private Sub cmdAddPo_Click()
    fla = "C"
    Combo3po.SetFocus
End Sub


Private Sub cmdAddPo_p_Click()
    fla = "P"
    Combo3po.SetFocus
End Sub

Private Sub cmdAddT10_Click()
    Combo3T10.SetFocus

End Sub

Private Sub cmdAddT9_Click()
    Combo3T9.SetFocus

End Sub

Private Sub cmdAddTm_Click()
    fla = "C"
    Combo3tm.SetFocus
End Sub

Private Sub cmdAddtm_p_Click()
    fla = "P"
    Combo3tm.SetFocus
End Sub


Private Sub cmdAddV_Click()
    fla = "C"
    Combo3v.SetFocus
End Sub

Private Sub cmdAddv_p_Click()
    fla = "P"
    Combo3v.SetFocus
End Sub


Private Sub cmdAddVg_Click()
    fla = "C"
    Combo3vg.SetFocus
End Sub

Private Sub cmdAddVg_p_Click()
    fla = "P"
    Combo3vg.SetFocus
End Sub

Private Sub cmdAddVp_Click()
    fla = "C"
    Combo3vp.SetFocus
End Sub

Private Sub cmdAddVp_p_Click()
    fla = "P"
    Combo3vp.SetFocus
End Sub


Private Sub cmdCancel_Click()
    Limpiar
    Combo1.SetFocus
End Sub

Private Sub cmdElim_Click()
    If InStr(Permiso, "B") = 0 Then
        MsgBox "No tiene autorización para dar de Baja", vbCritical
        Exit Sub
    End If
    
    EncontroVal = 0
    VerifInteg
    If EncontroVal = 0 Then
        res = MsgBox("¿ Confirma el borrado ?", 36)
        If res = 6 Then
            On Error GoTo ErrorHandlerB
            
            'DB.BeginTrans
            DB.Execute ("Delete * from MATERIALES where CODIGO = " & Combo1.Tag)
            'DB.CommitTrans
            cmdCancel_Click
        Else
            Exit Sub
        End If
    End If
    Exit Sub
    
ErrorHandlerB:
    MsgBox "Operación Anulada", 16
 '   DB.Rollback
    cmdCancel_Click
    Exit Sub

End Sub

Private Sub cmdGuard_Click()
    EncontroVal = 0
    ValidarDatos
    If EncontroVal = 0 Then Grabar
End Sub
Private Sub cmdImp_Click()
    If InStr(Permiso, "I") = 0 Then
        MsgBox "No tiene autorización para Imprimir", vbCritical
        Exit Sub
    End If
    Listado "MatPrima", CrystalReport1
End Sub

Private Sub cmdUp_Click()
    If Combo3.Text <> "" Then
        If Text2 <> "" Then
            Text2 = Text2 & " " & Combo3.Text
        Else
            Text2 = Combo3.Text
        End If
    End If
    If Combo4.Text <> "" Then
        If Text2 <> "" Then
            Text2 = Text2 & " " & Combo4.Text
        Else
            Text2 = Combo4.Text
        End If
    End If
    If Text3.Text <> "" Then
        If Text2 <> "" Then
            Text2 = Text2 & " " & Text3.Text
        Else
            Text2 = Text3.Text
        End If
    End If
    
    Combo3.Text = "": Combo3.Tag = ""
    Combo4.Text = "": Combo4.Tag = ""
    Text3.Text = ""
    If cmdAdd.Enabled = True Then cmdAdd.SetFocus
End Sub

Private Sub cmdUpA_Click()
    Select Case fla
    Case "C"
        If Combo3a.Text <> "" Then
            If Text2a <> "" Then
                Text2a = Text2a & " " & Combo3a.Text
            Else
                Text2a = Combo3a.Text
            End If
        End If
        If Combo4a.Text <> "" Then
            If Text2a <> "" Then
                Text2a = Text2a & " " & Combo4a.Text
            Else
                Text2a = Combo4a.Text
            End If
        End If
        If Text3a.Text <> "" Then
            If Text2a <> "" Then
                Text2a = Text2a & " " & Text3a.Text
            Else
                Text2a = Text3a.Text
            End If
        End If
        
        Combo3a.Text = "": Combo3a.Tag = ""
        Combo4a.Text = "": Combo4a.Tag = ""
        Text3a.Text = ""
        If cmdAddA.Enabled = True Then cmdAddA.SetFocus
    Case "P"
        If Combo3a.Text <> "" Then
            If Text2a_p <> "" Then
                Text2a_p = Text2a_p & " " & Combo3a.Text
            Else
                Text2a_p = Combo3a.Text
            End If
        End If
        If Combo4a.Text <> "" Then
            If Text2a_p <> "" Then
                Text2a_p = Text2a_p & " " & Combo4a.Text
            Else
                Text2a_p = Combo4a.Text
            End If
        End If
        If Text3a.Text <> "" Then
            If Text2a_p <> "" Then
                Text2a_p = Text2a_p & " " & Text3a.Text
            Else
                Text2a_p = Text3a.Text
            End If
        End If
        
        Combo3a.Text = "": Combo3a.Tag = ""
        Combo4a.Text = "": Combo4a.Tag = ""
        Text3a.Text = ""
        If cmdAddA_p.Enabled = True Then cmdAddA_p.SetFocus
    End Select
    fla = ""

End Sub

Private Sub cmdUpBs_Click()
    Select Case fla
    Case "C"
        If Combo3bs.Text <> "" Then
            If Text2bs <> "" Then
                Text2bs = Text2bs & " " & Combo3bs.Text
            Else
                Text2bs = Combo3bs.Text
            End If
        End If
        If Combo4bs.Text <> "" Then
            If Text2bs <> "" Then
                Text2bs = Text2bs & " " & Combo4bs.Text
            Else
                Text2bs = Combo4bs.Text
            End If
        End If
        If Text3bs.Text <> "" Then
            If Text2bs <> "" Then
                Text2bs = Text2bs & " " & Text3bs.Text
            Else
                Text2bs = Text3bs.Text
            End If
        End If
        
        Combo3bs.Text = "": Combo3bs.Tag = ""
        Combo4bs.Text = "": Combo4bs.Tag = ""
        Text3bs.Text = ""
        If cmdAddBs.Enabled = True Then cmdAddBs.SetFocus
    Case "P"
        If Combo3bs.Text <> "" Then
            If Text2bs_p <> "" Then
                Text2bs_p = Text2bs_p & " " & Combo3bs.Text
            Else
                Text2bs_p = Combo3bs.Text
            End If
        End If
        If Combo4bs.Text <> "" Then
            If Text2bs_p <> "" Then
                Text2bs_p = Text2bs_p & " " & Combo4bs.Text
            Else
                Text2bs_p = Combo4bs.Text
            End If
        End If
        If Text3bs.Text <> "" Then
            If Text2bs_p <> "" Then
                Text2bs_p = Text2bs_p & " " & Text3bs.Text
            Else
                Text2bs_p = Text3bs.Text
            End If
        End If
        
        Combo3bs.Text = "": Combo3bs.Tag = ""
        Combo4bs.Text = "": Combo4bs.Tag = ""
        Text3bs.Text = ""
        If cmdAddBs_p.Enabled = True Then cmdAddBs_p.SetFocus
    End Select
    fla = ""

End Sub

Private Sub cmdUpC_Click()
    Select Case fla
    
    Case "C"
        If Combo3c.Text <> "" Then
            If Text2c <> "" Then
                Text2c = Text2c & " " & Combo3c.Text
            Else
                Text2c = Combo3c.Text
            End If
        End If
        If Combo4c.Text <> "" Then
            If Text2c <> "" Then
                Text2c = Text2c & " " & Combo4c.Text
            Else
                Text2c = Combo4c.Text
            End If
        End If
        If Text3c.Text <> "" Then
            If Text2c <> "" Then
                Text2c = Text2c & " " & Text3c.Text
            Else
                Text2c = Text3c.Text
            End If
        End If
    
        Combo3c.Text = "": Combo3c.Tag = ""
        Combo4c.Text = "": Combo4c.Tag = ""
        Text3c.Text = ""
        If cmdAddC.Enabled = True Then cmdAddC.SetFocus
    Case "P"
        If Combo3c.Text <> "" Then
            If Text2c_p <> "" Then
                Text2c_p = Text2c_p & " " & Combo3c.Text
            Else
                Text2c_p = Combo3c.Text
            End If
        End If
        If Combo4c.Text <> "" Then
            If Text2c_p <> "" Then
                Text2c_p = Text2c_p & " " & Combo4c.Text
            Else
                Text2c_p = Combo4c.Text
            End If
        End If
        If Text3c.Text <> "" Then
            If Text2c_p <> "" Then
                Text2c_p = Text2c_p & " " & Text3c.Text
            Else
                Text2c_p = Text3c.Text
            End If
        End If
    
        Combo3c.Text = "": Combo3c.Tag = ""
        Combo4c.Text = "": Combo4c.Tag = ""
        Text3c.Text = ""
        If cmdAddc_p.Enabled = True Then cmdAddc_p.SetFocus
    
    End Select
    fla = ""
End Sub


Private Sub cmdUpCr_Click()
    Select Case fla
    Case "C"
        If Combo3cr.Text <> "" Then
            If Text2cr <> "" Then
                Text2cr = Text2cr & " " & Combo3cr.Text
            Else
                Text2cr = Combo3cr.Text
            End If
        End If
        If Combo4cr.Text <> "" Then
            If Text2cr <> "" Then
                Text2cr = Text2cr & " " & Combo4cr.Text
            Else
                Text2cr = Combo4cr.Text
            End If
        End If
        If Text3cr.Text <> "" Then
            If Text2cr <> "" Then
                Text2cr = Text2cr & " " & Text3cr.Text
            Else
                Text2cr = Text3cr.Text
            End If
        End If
        
        Combo3cr.Text = "": Combo3cr.Tag = ""
        Combo4cr.Text = "": Combo4cr.Tag = ""
        Text3cr.Text = ""
        If cmdAddcr.Enabled = True Then cmdAddcr.SetFocus
    Case "P"
        If Combo3cr.Text <> "" Then
            If Text2cr_p <> "" Then
                Text2cr_p = Text2cr_p & " " & Combo3cr.Text
            Else
                Text2cr_p = Combo3cr.Text
            End If
        End If
        If Combo4cr.Text <> "" Then
            If Text2cr_p <> "" Then
                Text2cr_p = Text2cr_p & " " & Combo4cr.Text
            Else
                Text2cr_p = Combo4cr.Text
            End If
        End If
        If Text3cr.Text <> "" Then
            If Text2cr_p <> "" Then
                Text2cr_p = Text2cr_p & " " & Text3cr.Text
            Else
                Text2cr_p = Text3cr.Text
            End If
        End If
        
        Combo3cr.Text = "": Combo3cr.Tag = ""
        Combo4cr.Text = "": Combo4cr.Tag = ""
        Text3cr.Text = ""
        If cmdAddcr_p.Enabled = True Then cmdAddcr_p.SetFocus
    End Select
    fla = ""
End Sub

Private Sub cmdUpD_Click()
    Select Case fla
    
    Case "C"
        If Combo3d.Text <> "" Then
            If Text2d <> "" Then
                Text2d = Text2d & " " & Combo3d.Text
            Else
                Text2d = Combo3d.Text
            End If
        End If
        If Combo4d.Text <> "" Then
            If Text2d <> "" Then
                Text2d = Text2d & " " & Combo4d.Text
            Else
                Text2d = Combo4d.Text
            End If
        End If
        If Text3d.Text <> "" Then
            If Text2d <> "" Then
                Text2d = Text2d & " " & Text3d.Text
            Else
                Text2d = Text3d.Text
            End If
        End If
    
        Combo3d.Text = "": Combo3d.Tag = ""
        Combo4d.Text = "": Combo4d.Tag = ""
        Text3d.Text = ""
        If cmdAddD.Enabled = True Then cmdAddD.SetFocus
    Case "P"
        If Combo3d.Text <> "" Then
            If Text2d_p <> "" Then
                Text2d_p = Text2d_p & " " & Combo3d.Text
            Else
                Text2d_p = Combo3d.Text
            End If
        End If
        If Combo4d.Text <> "" Then
            If Text2d_p <> "" Then
                Text2d_p = Text2d_p & " " & Combo4d.Text
            Else
                Text2d_p = Combo4d.Text
            End If
        End If
        If Text3d.Text <> "" Then
            If Text2d_p <> "" Then
                Text2d_p = Text2d_p & " " & Text3d.Text
            Else
                Text2d_p = Text3d.Text
            End If
        End If
    
        Combo3d.Text = "": Combo3d.Tag = ""
        Combo4d.Text = "": Combo4d.Tag = ""
        Text3d.Text = ""
        If cmdAddD_p.Enabled = True Then cmdAddD_p.SetFocus
    
    End Select
    fla = ""

End Sub

Private Sub cmdUpHe_Click()
    Select Case fla
    Case "C"
        If Combo3he.Text <> "" Then
            If Text2he <> "" Then
                Text2he = Text2he & " " & Combo3he.Text
            Else
                Text2he = Combo3he.Text
            End If
        End If
        If Combo4he.Text <> "" Then
            If Text2he <> "" Then
                Text2he = Text2he & " " & Combo4he.Text
            Else
                Text2he = Combo4he.Text
            End If
        End If
        If Text3he.Text <> "" Then
            If Text2he <> "" Then
                Text2he = Text2he & " " & Text3he.Text
            Else
                Text2he = Text3he.Text
            End If
        End If
        
        Combo3he.Text = "": Combo3he.Tag = ""
        Combo4he.Text = "": Combo4he.Tag = ""
        Text3he.Text = ""
        If cmdAddHe.Enabled = True Then cmdAddHe.SetFocus
    Case "P"
        If Combo3he.Text <> "" Then
            If Text2he_p <> "" Then
                Text2he_p = Text2he_p & " " & Combo3he.Text
            Else
                Text2he_p = Combo3he.Text
            End If
        End If
        If Combo4he.Text <> "" Then
            If Text2he_p <> "" Then
                Text2he_p = Text2he_p & " " & Combo4he.Text
            Else
                Text2he_p = Combo4he.Text
            End If
        End If
        If Text3he.Text <> "" Then
            If Text2he_p <> "" Then
                Text2he_p = Text2he_p & " " & Text3he.Text
            Else
                Text2he_p = Text3he.Text
            End If
        End If
        
        Combo3he.Text = "": Combo3he.Tag = ""
        Combo4he.Text = "": Combo4he.Tag = ""
        Text3he.Text = ""
        If cmdAddHe_p.Enabled = True Then cmdAddHe_p.SetFocus
    End Select
    fla = ""
End Sub

Private Sub cmdUpL_Click()
    Select Case fla
    Case "C"
        If Combo3l.Text <> "" Then
            If Text2l <> "" Then
                Text2l = Text2l & " " & Combo3l.Text
            Else
                Text2l = Combo3l.Text
            End If
        End If
        If Combo4l.Text <> "" Then
            If Text2l <> "" Then
                Text2l = Text2l & " " & Combo4l.Text
            Else
                Text2l = Combo4l.Text
            End If
        End If
        If Text3l.Text <> "" Then
            If Text2l <> "" Then
                Text2l = Text2l & " " & Text3l.Text
            Else
                Text2l = Text3l.Text
            End If
        End If
        
        Combo3l.Text = "": Combo3l.Tag = ""
        Combo4l.Text = "": Combo4l.Tag = ""
        Text3l.Text = ""
        If cmdAddL.Enabled = True Then cmdAddL.SetFocus
    Case "P"
        If Combo3l.Text <> "" Then
            If Text2l_p <> "" Then
                Text2l_p = Text2l_p & " " & Combo3l.Text
            Else
                Text2l_p = Combo3l.Text
            End If
        End If
        If Combo4l.Text <> "" Then
            If Text2l_p <> "" Then
                Text2l_p = Text2l_p & " " & Combo4l.Text
            Else
                Text2l_p = Combo4l.Text
            End If
        End If
        If Text3l.Text <> "" Then
            If Text2l_p <> "" Then
                Text2l_p = Text2l_p & " " & Text3l.Text
            Else
                Text2l_p = Text3l.Text
            End If
        End If
        
        Combo3l.Text = "": Combo3l.Tag = ""
        Combo4l.Text = "": Combo4l.Tag = ""
        Text3l.Text = ""
        If cmdAddL_p.Enabled = True Then cmdAddL_p.SetFocus
    End Select
    fla = ""

End Sub

Private Sub cmdUpM_Click()
    If Combo3m.Text <> "" Then
        If Text2m <> "" Then
            Text2m = Text2m & " " & Combo3m.Text
        Else
            Text2m = Combo3m.Text
        End If
    End If
    If Combo4m.Text <> "" Then
        If Text2m <> "" Then
            Text2m = Text2m & " " & Combo4m.Text
        Else
            Text2m = Combo4m.Text
        End If
    End If
    If Text3m.Text <> "" Then
        If Text2m <> "" Then
            Text2m = Text2m & " " & Text3m.Text
        Else
            Text2m = Text3m.Text
        End If
    End If
    
    Combo3m.Text = "": Combo3m.Tag = ""
    Combo4m.Text = "": Combo4m.Tag = ""
    Text3m.Text = ""
    If cmdAddM.Enabled = True Then cmdAddM.SetFocus
End Sub


Private Sub cmdUpMj_Click()
    Select Case fla
    Case "C"
        If Combo3mj.Text <> "" Then
            If Text2mj <> "" Then
                Text2mj = Text2mj & " " & Combo3mj.Text
            Else
                Text2mj = Combo3mj.Text
            End If
        End If
        If Combo4mj.Text <> "" Then
            If Text2mj <> "" Then
                Text2mj = Text2mj & " " & Combo4mj.Text
            Else
                Text2mj = Combo4mj.Text
            End If
        End If
        If Text3mj.Text <> "" Then
            If Text2mj <> "" Then
                Text2mj = Text2mj & " " & Text3mj.Text
            Else
                Text2mj = Text3mj.Text
            End If
        End If
        
        Combo3mj.Text = "": Combo3mj.Tag = ""
        Combo4mj.Text = "": Combo4mj.Tag = ""
        Text3mj.Text = ""
        If cmdAddMj.Enabled = True Then cmdAddMj.SetFocus
    Case "P"
        If Combo3mj.Text <> "" Then
            If Text2mj_p <> "" Then
                Text2mj_p = Text2mj_p & " " & Combo3mj.Text
            Else
                Text2mj_p = Combo3mj.Text
            End If
        End If
        If Combo4mj.Text <> "" Then
            If Text2mj_p <> "" Then
                Text2mj_p = Text2mj_p & " " & Combo4mj.Text
            Else
                Text2mj_p = Combo4mj.Text
            End If
        End If
        If Text3mj.Text <> "" Then
            If Text2mj_p <> "" Then
                Text2mj_p = Text2mj_p & " " & Text3mj.Text
            Else
                Text2mj_p = Text3mj.Text
            End If
        End If
        
        Combo3mj.Text = "": Combo3mj.Tag = ""
        Combo4mj.Text = "": Combo4mj.Tag = ""
        Text3mj.Text = ""
        If cmdAddMj_p.Enabled = True Then cmdAddMj_p.SetFocus
    End Select
    fla = ""
End Sub

Private Sub cmdUpMn_Click()
    Select Case fla
    Case "C"
        If Combo3mn.Text <> "" Then
            If Text2mn <> "" Then
                Text2mn = Text2mn & " " & Combo3mn.Text
            Else
                Text2mn = Combo3mn.Text
            End If
        End If
        If Combo4mn.Text <> "" Then
            If Text2mn <> "" Then
                Text2mn = Text2mn & " " & Combo4mn.Text
            Else
                Text2mn = Combo4mn.Text
            End If
        End If
        If Text3mn.Text <> "" Then
            If Text2mn <> "" Then
                Text2mn = Text2mn & " " & Text3mn.Text
            Else
                Text2mn = Text3mn.Text
            End If
        End If
        
        Combo3mn.Text = "": Combo3mn.Tag = ""
        Combo4mn.Text = "": Combo4mn.Tag = ""
        Text3mn.Text = ""
        If cmdAddmn.Enabled = True Then cmdAddmn.SetFocus
    Case "P"
        If Combo3mn.Text <> "" Then
            If Text2mn_p <> "" Then
                Text2mn_p = Text2mn_p & " " & Combo3mn.Text
            Else
                Text2mn_p = Combo3mn.Text
            End If
        End If
        If Combo4mn.Text <> "" Then
            If Text2mn_p <> "" Then
                Text2mn_p = Text2mn_p & " " & Combo4mn.Text
            Else
                Text2mn_p = Combo4mn.Text
            End If
        End If
        If Text3mn.Text <> "" Then
            If Text2mn_p <> "" Then
                Text2mn_p = Text2mn_p & " " & Text3mn.Text
            Else
                Text2mn_p = Text3mn.Text
            End If
        End If
        
        Combo3mn.Text = "": Combo3mn.Tag = ""
        Combo4mn.Text = "": Combo4mn.Tag = ""
        Text3mn.Text = ""
        If cmdAddmn_p.Enabled = True Then cmdAddmn_p.SetFocus
    End Select
    fla = ""
End Sub

Private Sub cmdUpP_Click()
    Select Case fla
    
    Case "C"
        If Combo3p.Text <> "" Then
            If Text2p <> "" Then
                Text2p = Text2p & " " & Combo3p.Text
            Else
                Text2p = Combo3p.Text
            End If
        End If
        If Combo4p.Text <> "" Then
            If Text2p <> "" Then
                Text2p = Text2p & " " & Combo4p.Text
            Else
                Text2p = Combo4p.Text
            End If
        End If
        If Text3p.Text <> "" Then
            If Text2p <> "" Then
                Text2p = Text2p & " " & Text3p.Text
            Else
                Text2p = Text3p.Text
            End If
        End If
    
        Combo3p.Text = "": Combo3p.Tag = ""
        Combo4p.Text = "": Combo4p.Tag = ""
        Text3p.Text = ""
        If cmdAddP.Enabled = True Then cmdAddP.SetFocus
    Case "P"
        If Combo3p.Text <> "" Then
            If Text2p_p <> "" Then
                Text2p_p = Text2p_p & " " & Combo3p.Text
            Else
                Text2p_p = Combo3p.Text
            End If
        End If
        If Combo4p.Text <> "" Then
            If Text2p_p <> "" Then
                Text2p_p = Text2p_p & " " & Combo4p.Text
            Else
                Text2p_p = Combo4p.Text
            End If
        End If
        If Text3p.Text <> "" Then
            If Text2p_p <> "" Then
                Text2p_p = Text2p_p & " " & Text3p.Text
            Else
                Text2p_p = Text3p.Text
            End If
        End If
        Combo3p.Text = "": Combo3p.Tag = ""
        Combo4p.Text = "": Combo4p.Tag = ""
        Text3p.Text = ""
        If cmdAddP_p.Enabled = True Then cmdAddP_p.SetFocus
    
    End Select
    fla = ""
End Sub

Private Sub cmdUpPe_Click()
    Select Case fla
    Case "C"
        If Combo3Pe.Text <> "" Then
            If Text2Pe <> "" Then
                Text2Pe = Text2Pe & " " & Combo3Pe.Text
            Else
                Text2Pe = Combo3Pe.Text
            End If
        End If
        If Combo4Pe.Text <> "" Then
            If Text2Pe <> "" Then
                Text2Pe = Text2Pe & " " & Combo4Pe.Text
            Else
                Text2Pe = Combo4Pe.Text
            End If
        End If
        If Text3Pe.Text <> "" Then
            If Text2Pe <> "" Then
                Text2Pe = Text2Pe & " " & Text3Pe.Text
            Else
                Text2Pe = Text3Pe.Text
            End If
        End If
        Combo3Pe.Text = "": Combo3Pe.Tag = ""
        Combo4Pe.Text = "": Combo4Pe.Tag = ""
        Text3Pe.Text = ""
        If cmdAddPe.Enabled = True Then cmdAddPe.SetFocus
    Case "P"
        If Combo3Pe.Text <> "" Then
            If Text2Pe_P <> "" Then
                Text2Pe_P = Text2Pe_P & " " & Combo3Pe.Text
            Else
                Text2Pe_P = Combo3Pe.Text
            End If
        End If
        If Combo4Pe.Text <> "" Then
            If Text2Pe_P <> "" Then
                Text2Pe_P = Text2Pe_P & " " & Combo4Pe.Text
            Else
                Text2Pe_P = Combo4Pe.Text
            End If
        End If
        If Text3Pe.Text <> "" Then
            If Text2Pe_P <> "" Then
                Text2Pe_P = Text2Pe_P & " " & Text3Pe.Text
            Else
                Text2Pe_P = Text3Pe.Text
            End If
        End If
        Combo3Pe.Text = "": Combo3Pe.Tag = ""
        Combo4Pe.Text = "": Combo4Pe.Tag = ""
        Text3Pe.Text = ""
        If cmdAddPe_p.Enabled = True Then cmdAddPe_p.SetFocus
    End Select
    fla = ""
End Sub

Private Sub cmdUpPi_Click()
    Select Case fla
    Case "C"
        If Combo3pi.Text <> "" Then
            If Text2pi <> "" Then
                Text2pi = Text2pi & " " & Combo3pi.Text
            Else
                Text2pi = Combo3pi.Text
            End If
        End If
        If Combo4pi.Text <> "" Then
            If Text2pi <> "" Then
                Text2pi = Text2pi & " " & Combo4pi.Text
            Else
                Text2pi = Combo4pi.Text
            End If
        End If
        If Text3pi.Text <> "" Then
            If Text2pi <> "" Then
                Text2pi = Text2pi & " " & Text3pi.Text
            Else
                Text2pi = Text3pi.Text
            End If
        End If
        Combo3pi.Text = "": Combo3pi.Tag = ""
        Combo4pi.Text = "": Combo4pi.Tag = ""
        Text3pi.Text = ""
        If cmdAddPi.Enabled = True Then cmdAddPi.SetFocus
    Case "P"
        If Combo3pi.Text <> "" Then
            If Text2pi_p <> "" Then
                Text2pi_p = Text2pi_p & " " & Combo3pi.Text
            Else
                Text2pi_p = Combo3pi.Text
            End If
        End If
        If Combo4pi.Text <> "" Then
            If Text2pi_p <> "" Then
                Text2pi_p = Text2pi_p & " " & Combo4pi.Text
            Else
                Text2pi_p = Combo4pi.Text
            End If
        End If
        If Text3pi.Text <> "" Then
            If Text2pi_p <> "" Then
                Text2pi_p = Text2pi_p & " " & Text3pi.Text
            Else
                Text2pi_p = Text3pi.Text
            End If
        End If
        Combo3pi.Text = "": Combo3pi.Tag = ""
        Combo4pi.Text = "": Combo4pi.Tag = ""
        Text3pi.Text = ""
        If cmdAddPi_p.Enabled = True Then cmdAddPi_p.SetFocus
    End Select
    fla = ""
End Sub

Private Sub cmdUpPo_Click()
    Select Case fla
    Case "C"
        If Combo3po.Text <> "" Then
            If Text2po <> "" Then
                Text2po = Text2po & " " & Combo3po.Text
            Else
                Text2po = Combo3po.Text
            End If
        End If
        If Combo4po.Text <> "" Then
            If Text2po <> "" Then
                Text2po = Text2po & " " & Combo4po.Text
            Else
                Text2po = Combo4po.Text
            End If
        End If
        If Text3po.Text <> "" Then
            If Text2po <> "" Then
                Text2po = Text2po & " " & Text3po.Text
            Else
                Text2po = Text3po.Text
            End If
        End If
        
        Combo3po.Text = "": Combo3po.Tag = ""
        Combo4po.Text = "": Combo4po.Tag = ""
        Text3po.Text = ""
        If cmdAddPo.Enabled = True Then cmdAddPo.SetFocus
    Case "P"
        If Combo3po.Text <> "" Then
            If Text2po_p <> "" Then
                Text2po_p = Text2po_p & " " & Combo3po.Text
            Else
                Text2po_p = Combo3po.Text
            End If
        End If
        If Combo4po.Text <> "" Then
            If Text2po_p <> "" Then
                Text2po_p = Text2po_p & " " & Combo4po.Text
            Else
                Text2po_p = Combo4po.Text
            End If
        End If
        If Text3po.Text <> "" Then
            If Text2po_p <> "" Then
                Text2po_p = Text2po_p & " " & Text3po.Text
            Else
                Text2po_p = Text3po.Text
            End If
        End If
        
        Combo3po.Text = "": Combo3po.Tag = ""
        Combo4po.Text = "": Combo4po.Tag = ""
        Text3po.Text = ""
        If cmdAddPo_p.Enabled = True Then cmdAddPo_p.SetFocus
    End Select
    fla = ""
End Sub

Private Sub cmdUpT10_Click()
    If Combo3T10.Text <> "" Then
        If Text2T10 <> "" Then
            Text2T10 = Text2T10 & " " & Combo3T10.Text
        Else
            Text2T10 = Combo3T10.Text
        End If
    End If
    If Combo4T10.Text <> "" Then
        If Text2T10 <> "" Then
            Text2T10 = Text2T10 & " " & Combo4T10.Text
        Else
            Text2T10 = Combo4T10.Text
        End If
    End If
    If Text3T10.Text <> "" Then
        If Text2T10 <> "" Then
            Text2T10 = Text2T10 & " " & Text3T10.Text
        Else
            Text2T10 = Text3T10.Text
        End If
    End If
    
    Combo3T10.Text = "": Combo3T10.Tag = ""
    Combo4T10.Text = "": Combo4T10.Tag = ""
    Text3T10.Text = ""
    If cmdAddT10.Enabled = True Then cmdAddT10.SetFocus

End Sub

Private Sub cmdUpTm_Click()
    Select Case fla
    Case "C"
        If Combo3tm.Text <> "" Then
            If Text2tm <> "" Then
                Text2tm = Text2tm & " " & Combo3tm.Text
            Else
                Text2tm = Combo3tm.Text
            End If
        End If
        If Combo4tm.Text <> "" Then
            If Text2tm <> "" Then
                Text2tm = Text2tm & " " & Combo4tm.Text
            Else
                Text2tm = Combo4tm.Text
            End If
        End If
        If Text3tm.Text <> "" Then
            If Text2tm <> "" Then
                Text2tm = Text2tm & " " & Text3tm.Text
            Else
                Text2tm = Text3tm.Text
            End If
        End If
        
        Combo3tm.Text = "": Combo3tm.Tag = ""
        Combo4tm.Text = "": Combo4tm.Tag = ""
        Text3tm.Text = ""
        If cmdAddTm.Enabled = True Then cmdAddTm.SetFocus
    Case "P"
        If Combo3tm.Text <> "" Then
            If Text2tm_p <> "" Then
                Text2tm_p = Text2tm_p & " " & Combo3tm.Text
            Else
                Text2tm_p = Combo3tm.Text
            End If
        End If
        If Combo4tm.Text <> "" Then
            If Text2tm_p <> "" Then
                Text2tm_p = Text2tm_p & " " & Combo4tm.Text
            Else
                Text2tm_p = Combo4tm.Text
            End If
        End If
        If Text3tm.Text <> "" Then
            If Text2tm_p <> "" Then
                Text2tm_p = Text2tm_p & " " & Text3tm.Text
            Else
                Text2tm_p = Text3tm.Text
            End If
        End If
        
        Combo3tm.Text = "": Combo3tm.Tag = ""
        Combo4tm.Text = "": Combo4tm.Tag = ""
        Text3tm.Text = ""
        If cmdAddtm_p.Enabled = True Then cmdAddtm_p.SetFocus
    End Select
    fla = ""
End Sub

Private Sub cmdUpV_Click()
    Select Case fla
    
    Case "C"
        If Combo3v.Text <> "" Then
            If Text2v <> "" Then
                Text2v = Text2v & " " & Combo3v.Text
            Else
                Text2v = Combo3v.Text
            End If
        End If
        If Combo4v.Text <> "" Then
            If Text2v <> "" Then
                Text2v = Text2v & " " & Combo4v.Text
            Else
                Text2v = Combo4v.Text
            End If
        End If
        If Text3v.Text <> "" Then
            If Text2v <> "" Then
                Text2v = Text2v & " " & Text3v.Text
            Else
                Text2v = Text3v.Text
            End If
        End If
    
        Combo3v.Text = "": Combo3v.Tag = ""
        Combo4v.Text = "": Combo4v.Tag = ""
        Text3v.Text = ""
        If cmdAddV.Enabled = True Then cmdAddV.SetFocus
    Case "P"
        If Combo3v.Text <> "" Then
            If Text2v_p <> "" Then
                Text2v_p = Text2v_p & " " & Combo3v.Text
            Else
                Text2v_p = Combo3v.Text
            End If
        End If
        If Combo4v.Text <> "" Then
            If Text2v_p <> "" Then
                Text2v_p = Text2v_p & " " & Combo4v.Text
            Else
                Text2v_p = Combo4v.Text
            End If
        End If
        If Text3v.Text <> "" Then
            If Text2v_p <> "" Then
                Text2v_p = Text2v_p & " " & Text3v.Text
            Else
                Text2v_p = Text3v.Text
            End If
        End If
    
        Combo3v.Text = "": Combo3v.Tag = ""
        Combo4v.Text = "": Combo4v.Tag = ""
        Text3v.Text = ""
        If cmdAddv_p.Enabled = True Then cmdAddv_p.SetFocus
    
    End Select
    fla = ""
End Sub

Private Sub cmdUpVg_Click()
    Select Case fla
    Case "C"
        If Combo3vg.Text <> "" Then
            If Text2vg <> "" Then
                Text2vg = Text2vg & " " & Combo3vg.Text
            Else
                Text2vg = Combo3vg.Text
            End If
        End If
        If Combo4vg.Text <> "" Then
            If Text2vg <> "" Then
                Text2vg = Text2vg & " " & Combo4vg.Text
            Else
                Text2vg = Combo4vg.Text
            End If
        End If
        If Text3vg.Text <> "" Then
            If Text2vg <> "" Then
                Text2vg = Text2vg & " " & Text3vg.Text
            Else
                Text2vg = Text3vg.Text
            End If
        End If
        
        Combo3vg.Text = "": Combo3vg.Tag = ""
        Combo4vg.Text = "": Combo4vg.Tag = ""
        Text3vg.Text = ""
        If cmdAddVg.Enabled = True Then cmdAddVg.SetFocus
    Case "P"
        If Combo3vg.Text <> "" Then
            If Text2vg_p <> "" Then
                Text2vg_p = Text2vg_p & " " & Combo3vg.Text
            Else
                Text2vg_p = Combo3vg.Text
            End If
        End If
        If Combo4vg.Text <> "" Then
            If Text2vg_p <> "" Then
                Text2vg_p = Text2vg_p & " " & Combo4vg.Text
            Else
                Text2vg_p = Combo4vg.Text
            End If
        End If
        If Text3vg.Text <> "" Then
            If Text2vg_p <> "" Then
                Text2vg_p = Text2vg_p & " " & Text3vg.Text
            Else
                Text2vg_p = Text3vg.Text
            End If
        End If
        
        Combo3vg.Text = "": Combo3vg.Tag = ""
        Combo4vg.Text = "": Combo4vg.Tag = ""
        Text3vg.Text = ""
        If cmdAddVg_p.Enabled = True Then cmdAddVg_p.SetFocus
    End Select
    fla = ""
End Sub

Private Sub cmdUpVp_Click()
    Select Case fla
    Case "C"
        If Combo3vp.Text <> "" Then
            If Text2vp <> "" Then
                Text2vp = Text2vp & " " & Combo3vp.Text
            Else
                Text2vp = Combo3vp.Text
            End If
        End If
        If Combo4vp.Text <> "" Then
            If Text2vp <> "" Then
                Text2vp = Text2vp & " " & Combo4vp.Text
            Else
                Text2vp = Combo4vp.Text
            End If
        End If
        If Text3vp.Text <> "" Then
            If Text2vp <> "" Then
                Text2vp = Text2vp & " " & Text3vp.Text
            Else
                Text2vp = Text3vp.Text
            End If
        End If
        
        Combo3vp.Text = "": Combo3vp.Tag = ""
        Combo4vp.Text = "": Combo4vp.Tag = ""
        Text3vp.Text = ""
        If cmdAddVp.Enabled = True Then cmdAddVp.SetFocus
    Case "P"
        If Combo3vp.Text <> "" Then
            If Text2vp_p <> "" Then
                Text2vp_p = Text2vp_p & " " & Combo3vp.Text
            Else
                Text2vp_p = Combo3vp.Text
            End If
        End If
        If Combo4vp.Text <> "" Then
            If Text2vp_p <> "" Then
                Text2vp_p = Text2vp_p & " " & Combo4vp.Text
            Else
                Text2vp_p = Combo4vp.Text
            End If
        End If
        If Text3vp.Text <> "" Then
            If Text2vp_p <> "" Then
                Text2vp_p = Text2vp_p & " " & Text3vp.Text
            Else
                Text2vp_p = Text3vp.Text
            End If
        End If
        
        Combo3vp.Text = "": Combo3vp.Tag = ""
        Combo4vp.Text = "": Combo4vp.Tag = ""
        Text3vp.Text = ""
        If cmdAddVp_p.Enabled = True Then cmdAddVp_p.SetFocus
    End Select
    fla = ""
End Sub


Private Sub Combo1_GotFocus()
    If Combo1 = "" Then
        Combo1 = "?"
        Combo1.SelStart = 1
    End If
End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo1.Text = "" Then
            Alta
            Exit Sub
        End If
        BCombo Me, Combo1, "Materiales", "DESCRIPCION", "CODIGO", 2, "", tMat
        If Combo1.Tag <> "" Then
            TraerDatos
            cmdCancel.SetFocus
        End If
    End If
End Sub

Private Sub Combo2_GotFocus()
    Foco Combo2
End Sub


Private Sub Combo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo2.Text <> "" Then
            BCombo Me, Combo2, "Unidades", "IdUnidad", "IdUnidad", 2, "", tUni
            If Combo2.Tag <> "" Then Text4.SetFocus
        End If
    End If
End Sub


Private Sub Combo3_GotFocus()
    Foco Combo3
End Sub


Private Sub Combo3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3.Text <> "" Then
            BCombo Me, Combo3, "Costos_formula_items", "Descripcion", "IdItem", 2, "", tIt
            If Combo3.Tag <> "" Then Combo4.SetFocus
        Else
            Combo3.Tag = ""
            Combo4.SetFocus
        End If
    End If
End Sub


Private Sub Combo3a_GotFocus()
    Foco Combo3a
End Sub


Private Sub Combo3a_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3a.Text <> "" Then
            BCombo Me, Combo3a, "Costos_formula_items", "Descripcion", "IdItem", 2, "", tIt
            If Combo3a.Tag <> "" Then Combo4a.SetFocus
        Else
            Combo3a.Tag = ""
            Combo4a.SetFocus
        End If
    End If
End Sub


Private Sub Combo3b_GotFocus()
    Foco Combo3b
End Sub


Private Sub Combo3b_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3b.Text <> "" Then
            BCombo Me, Combo3b, "Costos_formula_items", "Descripcion", "IdItem", 2, "", tIt
            If Combo3b.Tag <> "" Then Combo4b.SetFocus
        Else
            Combo3b.Tag = ""
            Combo4b.SetFocus
        End If
    End If
End Sub


Private Sub Combo3bs_GotFocus()
    Foco Combo3bs
End Sub


Private Sub Combo3bs_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3bs.Text <> "" Then
            BCombo Me, Combo3bs, "Costos_formula_items", "Descripcion", "IdItem", 2, "", tIt
            If Combo3bs.Tag <> "" Then Combo4bs.SetFocus
        Else
            Combo3bs.Tag = ""
            Combo4bs.SetFocus
        End If
    End If
End Sub


Private Sub Combo3c_GotFocus()
    Foco Combo3c
End Sub


Private Sub Combo3c_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3c.Text <> "" Then
            BCombo Me, Combo3c, "Costos_formula_items", "Descripcion", "IdItem", 2, "", tIt
            If Combo3c.Tag <> "" Then Combo4c.SetFocus
        Else
            Combo3c.Tag = ""
            Combo4c.SetFocus
        End If
    End If
End Sub


Private Sub Combo3cr_GotFocus()
    Foco Combo3cr
End Sub


Private Sub Combo3cr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3cr.Text <> "" Then
            BCombo Me, Combo3cr, "Costos_formula_items", "Descripcion", "IdItem", 2, "", tIt
            If Combo3cr.Tag <> "" Then Combo4cr.SetFocus
        Else
            Combo3cr.Tag = ""
            Combo4cr.SetFocus
        End If
    End If
End Sub


Private Sub Combo3d_GotFocus()
    Foco Combo3d
End Sub


Private Sub Combo3d_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3d.Text <> "" Then
            BCombo Me, Combo3d, "Costos_formula_items", "Descripcion", "IdItem", 2, "", tIt
            If Combo3d.Tag <> "" Then Combo4d.SetFocus
        Else
            Combo3d.Tag = ""
            Combo4d.SetFocus
        End If
    End If
End Sub


Private Sub Combo3he_GotFocus()
    Foco Combo3he
End Sub


Private Sub Combo3he_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3he.Text <> "" Then
            BCombo Me, Combo3he, "Costos_formula_items", "Descripcion", "IdItem", 2, "", tIt
            If Combo3he.Tag <> "" Then Combo4he.SetFocus
        Else
            Combo3he.Tag = ""
            Combo4he.SetFocus
        End If
    End If
End Sub


Private Sub Combo3l_GotFocus()
    Foco Combo3l
End Sub


Private Sub Combo3l_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3l.Text <> "" Then
            BCombo Me, Combo3l, "Costos_formula_items", "Descripcion", "IdItem", 2, "", tIt
            If Combo3l.Tag <> "" Then Combo4l.SetFocus
        Else
            Combo3l.Tag = ""
            Combo4l.SetFocus
        End If
    End If
End Sub


Private Sub Combo3m_GotFocus()
    Foco Combo3m
End Sub


Private Sub Combo3m_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3m.Text <> "" Then
            BCombo Me, Combo3m, "Costos_formula_items", "Descripcion", "IdItem", 2, "", tIt
            If Combo3m.Tag <> "" Then Combo4m.SetFocus
        Else
            Combo3m.Tag = ""
            Combo4m.SetFocus
        End If
    End If
End Sub


Private Sub Combo3mj_GotFocus()
    Foco Combo3mj
End Sub


Private Sub Combo3mj_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3mj.Text <> "" Then
            BCombo Me, Combo3mj, "Costos_formula_items", "Descripcion", "IdItem", 2, "", tIt
            If Combo3mj.Tag <> "" Then Combo4mj.SetFocus
        Else
            Combo3mj.Tag = ""
            Combo4mj.SetFocus
        End If
    End If
End Sub


Private Sub Combo3mn_GotFocus()
    Foco Combo3mn
End Sub


Private Sub Combo3mn_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3mn.Text <> "" Then
            BCombo Me, Combo3mn, "Costos_formula_items", "Descripcion", "IdItem", 2, "", tIt
            If Combo3mn.Tag <> "" Then Combo4mn.SetFocus
        Else
            Combo3mn.Tag = ""
            Combo4mn.SetFocus
        End If
    End If
End Sub


Private Sub Combo3p_GotFocus()
    Foco Combo3p
End Sub


Private Sub Combo3p_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3p.Text <> "" Then
            BCombo Me, Combo3p, "Costos_formula_items", "Descripcion", "IdItem", 2, "", tIt
            If Combo3p.Tag <> "" Then Combo4p.SetFocus
        Else
            Combo3p.Tag = ""
            Combo4p.SetFocus
        End If
    End If
End Sub


Private Sub Combo3Pe_GotFocus()
    Foco Combo3Pe
End Sub


Private Sub Combo3Pe_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3Pe.Text <> "" Then
            BCombo Me, Combo3Pe, "Costos_formula_items", "Descripcion", "IdItem", 2, "", tIt
            If Combo3Pe.Tag <> "" Then Combo4Pe.SetFocus
        Else
            Combo3Pe.Tag = ""
            Combo4Pe.SetFocus
        End If
    End If
End Sub


Private Sub Combo3pi_GotFocus()
    Foco Combo3pi
End Sub


Private Sub Combo3pi_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3pi.Text <> "" Then
            BCombo Me, Combo3pi, "Costos_formula_items", "Descripcion", "IdItem", 2, "", tIt
            If Combo3pi.Tag <> "" Then Combo4pi.SetFocus
        Else
            Combo3pi.Tag = ""
            Combo4pi.SetFocus
        End If
    End If
End Sub


Private Sub Combo3po_GotFocus()
    Foco Combo3po
End Sub


Private Sub Combo3po_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3po.Text <> "" Then
            BCombo Me, Combo3po, "Costos_formula_items", "Descripcion", "IdItem", 2, "", tIt
            If Combo3po.Tag <> "" Then Combo4po.SetFocus
        Else
            Combo3po.Tag = ""
            Combo4po.SetFocus
        End If
    End If
End Sub


Private Sub Combo3T10_GotFocus()
    Foco Combo3T10
End Sub

Private Sub Combo3T10_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3T10.Text <> "" Then
            BCombo Me, Combo3T10, "Costos_formula_items", "Descripcion", "IdItem", 2, "", tIt
            If Combo3T10.Tag <> "" Then Combo4T10.SetFocus
        Else
            Combo3T10.Tag = ""
            Combo4T10.SetFocus
        End If
    End If

End Sub

Private Sub Combo3T9_GotFocus()
    Foco Combo3T9
End Sub

Private Sub Combo3T9_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3T9.Text <> "" Then
            BCombo Me, Combo3T9, "Costos_formula_items", "Descripcion", "IdItem", 2, "", tIt
            If Combo3T9.Tag <> "" Then Combo4T9.SetFocus
        Else
            Combo3T9.Tag = ""
            Combo4T9.SetFocus
        End If
    End If
End Sub

Private Sub Combo3tm_GotFocus()
    Foco Combo3tm
End Sub


Private Sub Combo3tm_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3tm.Text <> "" Then
            BCombo Me, Combo3tm, "Costos_formula_items", "Descripcion", "IdItem", 2, "", tIt
            If Combo3tm.Tag <> "" Then Combo4tm.SetFocus
        Else
            Combo3tm.Tag = ""
            Combo4tm.SetFocus
        End If
    End If
End Sub


Private Sub Combo3v_GotFocus()
    Foco Combo3v
End Sub


Private Sub Combo3v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3v.Text <> "" Then
            BCombo Me, Combo3v, "Costos_formula_items", "Descripcion", "IdItem", 2, "", tIt
            If Combo3v.Tag <> "" Then Combo4v.SetFocus
        Else
            Combo3v.Tag = ""
            Combo4v.SetFocus
        End If
    End If
End Sub


Private Sub Combo3vg_GotFocus()
    Foco Combo3vg
End Sub


Private Sub Combo3vg_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3vg.Text <> "" Then
            BCombo Me, Combo3vg, "Costos_formula_items", "Descripcion", "IdItem", 2, "", tIt
            If Combo3vg.Tag <> "" Then Combo4vg.SetFocus
        Else
            Combo3vg.Tag = ""
            Combo4vg.SetFocus
        End If
    End If
End Sub


Private Sub Combo3vp_GotFocus()
    Foco Combo3vp
End Sub

Private Sub Combo3vp_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3vp.Text <> "" Then
            BCombo Me, Combo3vp, "Costos_formula_items", "Descripcion", "IdItem", 2, "", tIt
            If Combo3vp.Tag <> "" Then Combo4vp.SetFocus
        Else
            Combo3vp.Tag = ""
            Combo4vp.SetFocus
        End If
    End If
End Sub


Private Sub Combo4_GotFocus()
    Foco Combo4
End Sub


Private Sub Combo4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo4.Text <> "" Then
            If InStr(1, "+-*/()", Combo4.Text) > 0 Then
                Combo4.Tag = Combo4.Text
            Else
                Combo4.Text = "": Combo4.Tag = ""
            End If
        Else
            Combo4.Tag = ""
        End If
        Text3.SetFocus
    End If
End Sub


Private Sub Combo4a_GotFocus()
    Foco Combo4a
End Sub


Private Sub Combo4a_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo4a.Text <> "" Then
            If InStr(1, "+-*/()", Combo4a.Text) > 0 Then
                Combo4a.Tag = Combo4a.Text
            Else
                Combo4a.Text = "": Combo4a.Tag = ""
            End If
        Else
            Combo4a.Tag = ""
        End If
        Text3a.SetFocus
    End If
End Sub


Private Sub Combo4b_GotFocus()
    Foco Combo4b
End Sub


Private Sub Combo4b_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo4b.Text <> "" Then
            If InStr(1, "+-*/()", Combo4b.Text) > 0 Then
                Combo4b.Tag = Combo4b.Text
            Else
                Combo4b.Text = "": Combo4b.Tag = ""
            End If
        Else
            Combo4b.Tag = ""
        End If
        Text3b.SetFocus
    End If
End Sub


Private Sub Combo4bs_GotFocus()
    Foco Combo4bs
End Sub


Private Sub Combo4bs_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo4bs.Text <> "" Then
            If InStr(1, "+-*/()", Combo4bs.Text) > 0 Then
                Combo4bs.Tag = Combo4bs.Text
            Else
                Combo4bs.Text = "": Combo4bs.Tag = ""
            End If
        Else
            Combo4bs.Tag = ""
        End If
        Text3bs.SetFocus
    End If
End Sub


Private Sub Combo4c_GotFocus()
    Foco Combo4c
End Sub


Private Sub Combo4c_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo4c.Text <> "" Then
            If InStr(1, "+-*/()", Combo4c.Text) > 0 Then
                Combo4c.Tag = Combo4c.Text
            Else
                Combo4c.Text = "": Combo4c.Tag = ""
            End If
        Else
            Combo4c.Tag = ""
        End If
        Text3c.SetFocus
    End If
End Sub


Private Sub Combo4cr_GotFocus()
    Foco Combo4cr
End Sub


Private Sub Combo4cr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo4cr.Text <> "" Then
            If InStr(1, "+-*/()", Combo4cr.Text) > 0 Then
                Combo4cr.Tag = Combo4cr.Text
            Else
                Combo4cr.Text = "": Combo4cr.Tag = ""
            End If
        Else
            Combo4cr.Tag = ""
        End If
        Text3cr.SetFocus
    End If
End Sub


Private Sub Combo4d_GotFocus()
    Foco Combo4d
End Sub


Private Sub Combo4d_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo4d.Text <> "" Then
            If InStr(1, "+-*/()", Combo4d.Text) > 0 Then
                Combo4d.Tag = Combo4d.Text
            Else
                Combo4d.Text = "": Combo4d.Tag = ""
            End If
        Else
            Combo4d.Tag = ""
        End If
        Text3d.SetFocus
    End If
End Sub


Private Sub Combo4he_GotFocus()
    Foco Combo4he
End Sub

Private Sub Combo4he_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo4he.Text <> "" Then
            If InStr(1, "+-*/()", Combo4he.Text) > 0 Then
                Combo4he.Tag = Combo4he.Text
            Else
                Combo4he.Text = "": Combo4he.Tag = ""
            End If
        Else
            Combo4he.Tag = ""
        End If
        Text3he.SetFocus
    End If
End Sub


Private Sub Combo4l_GotFocus()
    Foco Combo4l
End Sub


Private Sub Combo4l_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo4l.Text <> "" Then
            If InStr(1, "+-*/()", Combo4l.Text) > 0 Then
                Combo4l.Tag = Combo4l.Text
            Else
                Combo4l.Text = "": Combo4l.Tag = ""
            End If
        Else
            Combo4l.Tag = ""
        End If
        Text3l.SetFocus
    End If
End Sub

Private Sub Combo4m_GotFocus()
    Foco Combo4m
End Sub


Private Sub Combo4m_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo4m.Text <> "" Then
            If InStr(1, "+-*/()", Combo4m.Text) > 0 Then
                Combo4m.Tag = Combo4m.Text
            Else
                Combo4m.Text = "": Combo4m.Tag = ""
            End If
        Else
            Combo4m.Tag = ""
        End If
        Text3m.SetFocus
    End If
End Sub


Private Sub Combo4mj_GotFocus()
    Foco Combo4mj
End Sub


Private Sub Combo4mj_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo4mj.Text <> "" Then
            If InStr(1, "+-*/()", Combo4mj.Text) > 0 Then
                Combo4mj.Tag = Combo4mj.Text
            Else
                Combo4mj.Text = "": Combo4mj.Tag = ""
            End If
        Else
            Combo4mj.Tag = ""
        End If
        Text3mj.SetFocus
    End If
End Sub


Private Sub Combo4mn_GotFocus()
    Foco Combo4mn
End Sub


Private Sub Combo4mn_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo4mn.Text <> "" Then
            If InStr(1, "+-*/()", Combo4mn.Text) > 0 Then
                Combo4mn.Tag = Combo4mn.Text
            Else
                Combo4mn.Text = "": Combo4mn.Tag = ""
            End If
        Else
            Combo4mn.Tag = ""
        End If
        Text3mn.SetFocus
    End If

End Sub


Private Sub Combo4p_GotFocus()
    Foco Combo4p
End Sub


Private Sub Combo4p_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo4p.Text <> "" Then
            If InStr(1, "+-*/()", Combo4p.Text) > 0 Then
                Combo4p.Tag = Combo4p.Text
            Else
                Combo4p.Text = "": Combo4p.Tag = ""
            End If
        Else
            Combo4p.Tag = ""
        End If
        Text3p.SetFocus
    End If
End Sub


Private Sub Combo4Pe_GotFocus()
    Foco Combo4Pe
End Sub


Private Sub Combo4Pe_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo4Pe.Text <> "" Then
            If InStr(1, "+-*/()", Combo4Pe.Text) > 0 Then
                Combo4Pe.Tag = Combo4Pe.Text
            Else
                Combo4Pe.Text = "": Combo4Pe.Tag = ""
            End If
        Else
            Combo4Pe.Tag = ""
        End If
        Text3Pe.SetFocus
    End If
End Sub


Private Sub Combo4pi_GotFocus()
    Foco Combo4pi
End Sub


Private Sub Combo4pi_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo4pi.Text <> "" Then
            If InStr(1, "+-*/()", Combo4pi.Text) > 0 Then
                Combo4pi.Tag = Combo4pi.Text
            Else
                Combo4pi.Text = "": Combo4pi.Tag = ""
            End If
        Else
            Combo4pi.Tag = ""
        End If
        Text3pi.SetFocus
    End If
End Sub


Private Sub Combo4po_GotFocus()
    Foco Combo4po
End Sub


Private Sub Combo4po_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo4po.Text <> "" Then
            If InStr(1, "+-*/()", Combo4po.Text) > 0 Then
                Combo4po.Tag = Combo4po.Text
            Else
                Combo4po.Text = "": Combo4po.Tag = ""
            End If
        Else
            Combo4po.Tag = ""
        End If
        Text3po.SetFocus
    End If
End Sub


Private Sub Combo4T10_GotFocus()
    Foco Combo4T10
End Sub

Private Sub Combo4T10_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo4T10.Text <> "" Then
            If InStr(1, "+-*/()", Combo4T10.Text) > 0 Then
                Combo4T10.Tag = Combo4T10.Text
            Else
                Combo4T10.Text = "": Combo4T10.Tag = ""
            End If
        Else
            Combo4T10.Tag = ""
        End If
        Text3T10.SetFocus
    End If

End Sub

Private Sub Combo4T9_GotFocus()
    Foco Combo4T9
End Sub

Private Sub Combo4T9_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo4T9.Text <> "" Then
            If InStr(1, "+-*/()", Combo4T9.Text) > 0 Then
                Combo4T9.Tag = Combo4T9.Text
            Else
                Combo4T9.Text = "": Combo4T9.Tag = ""
            End If
        Else
            Combo4T9.Tag = ""
        End If
        Text3T9.SetFocus
    End If

End Sub

Private Sub Combo4tm_GotFocus()
    Foco Combo4tm
End Sub


Private Sub Combo4tm_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo4tm.Text <> "" Then
            If InStr(1, "+-*/()", Combo4tm.Text) > 0 Then
                Combo4tm.Tag = Combo4tm.Text
            Else
                Combo4tm.Text = "": Combo4tm.Tag = ""
            End If
        Else
            Combo4tm.Tag = ""
        End If
        Text3tm.SetFocus
    End If
End Sub


Private Sub Combo4v_GotFocus()
    Foco Combo4v
End Sub


Private Sub Combo4v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo4v.Text <> "" Then
            If InStr(1, "+-*/()", Combo4v.Text) > 0 Then
                Combo4v.Tag = Combo4v.Text
            Else
                Combo4v.Text = "": Combo4v.Tag = ""
            End If
        Else
            Combo4v.Tag = ""
        End If
        Text3v.SetFocus
    End If
End Sub


Private Sub Combo4vg_GotFocus()
    Foco Combo4vg
End Sub


Private Sub Combo4vg_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo4vg.Text <> "" Then
            If InStr(1, "+-*/()", Combo4vg.Text) > 0 Then
                Combo4vg.Tag = Combo4vg.Text
            Else
                Combo4vg.Text = "": Combo4vg.Tag = ""
            End If
        Else
            Combo4vg.Tag = ""
        End If
        Text3vg.SetFocus
    End If
End Sub


Private Sub Combo4vp_GotFocus()
    Foco Combo4vp
End Sub

Private Sub Combo4vp_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo4vp.Text <> "" Then
            If InStr(1, "+-*/()", Combo4vp.Text) > 0 Then
                Combo4vp.Tag = Combo4vp.Text
            Else
                Combo4vp.Text = "": Combo4vp.Tag = ""
            End If
        Else
            Combo4vp.Tag = ""
        End If
        Text3vp.SetFocus
    End If
End Sub


Private Sub Command1_Click()
    Text2 = ""
End Sub




Private Sub Command1a_Click()
    Text2a = ""
End Sub

Private Sub Command1a_p_Click()
    Text2a_p = ""
End Sub

Private Sub Command1B_Click()
    Text2b = ""
End Sub


Private Sub Command1bs_Click()
    Text2bs = ""
End Sub


Private Sub Command1bs_p_Click()
    Text2bs_p = ""
End Sub

Private Sub Command1c_Click()
    Text2c = ""
End Sub


Private Sub Command1c_p_Click()
    Text2c_p = ""
End Sub

Private Sub Command1cr_Click()
    Text2cr = ""
End Sub

Private Sub Command1cr_p_Click()
    Text2cr_p = ""
End Sub

Private Sub Command1d_Click()
    Text2p = ""
End Sub

Private Sub Command1d_p_Click()
    Text2d_p = ""
End Sub

Private Sub Command1He_Click()
    Text2he = ""
End Sub

Private Sub Command1He_p_Click()
    Text2he_p = ""
End Sub

Private Sub Command1L_Click()
    Text2l = ""
End Sub

Private Sub Command1L_p_Click()
    Text2l_p = ""
End Sub

Private Sub Command1m_Click()
    Text2m = ""
End Sub


Private Sub Command1mj_Click()
    Text2mj = ""
End Sub

Private Sub Command1mj_p_Click()
    Text2mj_p = ""
End Sub

Private Sub Command1mn_Click()
    Text2mn = ""
End Sub

Private Sub Command1mn_p_Click()
    Text2mn_p = ""
End Sub


Private Sub Command1P_Click()
    Text2p = ""
End Sub

Private Sub Command1P_p_Click()
    Text2p_p = ""
End Sub

Private Sub Command1Pe_Click()
    Text2Pe = ""
End Sub

Private Sub Command1Pe_p_Click()
    Text2Pe_P = ""
End Sub

Private Sub Command1pi_Click()
    Text2pi = ""
End Sub

Private Sub Command1pi_p_Click()
    Text2pi_p = ""
End Sub

Private Sub Command1Po_Click()
    Text2po = ""
End Sub


Private Sub Command1Po_p_Click()
    Text2po_p = ""
End Sub

Private Sub Command1T10_Click()
    Text2T10 = ""
End Sub

Private Sub Command1T9_Click()
    Text2T9 = ""
End Sub

Private Sub Command1tm_Click()
    Text2tm = ""
End Sub

Private Sub Command1tm_p_Click()
    Text2tm_p = ""
End Sub

Private Sub Command1v_Click()
    Text2v = ""
End Sub

Private Sub Command1v_p_Click()
    Text2v_p = ""
End Sub


Private Sub Command1Vg_Click()
    Text2vg = ""
End Sub

Private Sub Command1Vp_Click()
    Text2vp = ""
End Sub

Private Sub Command2Vg_p_Click()
    Text2vg_p = ""
End Sub

Private Sub Command2Vp_p_Click()
    Text2vp_p = ""
End Sub

Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Consultar", vbCritical
        Unload Me
    Else
        Combo1.SetFocus
    End If
End Sub

Private Sub TraerDatos()
    Combo1.Enabled = False
    cmdGuard.Enabled = True
    cmdCancel.Enabled = True
    cmdElim.Enabled = True
    SSTab1.Enabled = True
    '-------------------------------------------------------
    'Campos <<<
    tMat.Index = "Codigo"
    tMat.Seek "=", Combo1.Tag
    If Not tMat.NoMatch Then
        If tMat("Descripcion") <> "" Then Text1.Text = tMat("Descripcion")
        U = "'" & tMat("IdUnidad") & "'"
        'Traigo Me, "Unidades", "IdUnidad", U, "IdUnidad", Combo2
        If tMat("IdUnidad") <> "" Then Combo2.Text = tMat("IdUnidad"): Combo2.Tag = tMat("IdUnidad")
        If tMat("Pcio_Costo") <> "" Then Text4.Text = tMat("Pcio_Costo")
        If tMat("Formula_Costo") <> "" Then Text2.Text = tMat("Formula_Costo")
        If tMat("Formula_Costo_Modulos") <> "" Then Text2m.Text = tMat("Formula_Costo_Modulos")
        If tMat("Formula_Costo_Cenefas") <> "" Then Text2c.Text = tMat("Formula_Costo_Cenefas")
        If tMat("Formula_Pcio_Cenefas") <> "" Then Text2c_p.Text = tMat("Formula_Pcio_Cenefas")
        If tMat("Formula_Costo_TapaMod") <> "" Then Text2tm.Text = tMat("Formula_Costo_TapaMod")
        If tMat("Formula_Pcio_TapaMod") <> "" Then Text2tm_p.Text = tMat("Formula_Pcio_TapaMod")
        If tMat("Formula_Costo_CrucRet") <> "" Then Text2cr.Text = tMat("Formula_Costo_CrucRet")
        If tMat("Formula_Pcio_CrucRet") <> "" Then Text2cr_p.Text = tMat("Formula_Pcio_CrucRet")
        If tMat("Formula_Costo_Vinculos") <> "" Then Text2v.Text = tMat("Formula_Costo_Vinculos")
        If tMat("Formula_Pcio_Vinculos") <> "" Then Text2v_p.Text = tMat("Formula_Pcio_Vinculos")
        If tMat("Formula_Costo_Mensulas") <> "" Then Text2mn.Text = tMat("Formula_Costo_Mensulas")
        If tMat("Formula_Pcio_Mensulas") <> "" Then Text2mn_p.Text = tMat("Formula_Pcio_Mensulas")
        If tMat("Formula_Costo_Barrales") <> "" Then Text2b.Text = tMat("Formula_Costo_Barrales")
        If tMat("Formula_Costo_Dados") <> "" Then Text2d.Text = tMat("Formula_Costo_Dados")
        If tMat("Formula_Pcio_Dados") <> "" Then Text2d_p.Text = tMat("Formula_Pcio_Dados")
        If tMat("Formula_Costo_Plataf") <> "" Then Text2p.Text = tMat("Formula_Costo_Plataf")
        If tMat("Formula_Pcio_Plataf") <> "" Then Text2p_p.Text = tMat("Formula_Pcio_Plataf")
        If tMat("Formula_Costo_Anclajes") <> "" Then Text2a.Text = tMat("Formula_Costo_Anclajes")
        If tMat("Formula_Pcio_Anclajes") <> "" Then Text2a_p.Text = tMat("Formula_Pcio_Anclajes")
        If tMat("Formula_Costo_Bases") <> "" Then Text2bs.Text = tMat("Formula_Costo_Bases")
        If tMat("Formula_Pcio_Bases") <> "" Then Text2bs_p.Text = tMat("Formula_Pcio_Bases")
        If tMat("Formula_Costo_Lajas") <> "" Then Text2l.Text = tMat("Formula_Costo_Lajas")
        If tMat("Formula_Pcio_Lajas") <> "" Then Text2l_p.Text = tMat("Formula_Pcio_Lajas")
        If tMat("Formula_Costo_Mojones") <> "" Then Text2mj.Text = tMat("Formula_Costo_Mojones")
        If tMat("Formula_Pcio_Mojones") <> "" Then Text2mj_p.Text = tMat("Formula_Pcio_Mojones")
        If tMat("Formula_Costo_Pilares") <> "" Then Text2pi.Text = tMat("Formula_Costo_Pilares")
        If tMat("Formula_Pcio_Pilares") <> "" Then Text2pi_p.Text = tMat("Formula_Pcio_Pilares")
        If tMat("Formula_Costo_Postes") <> "" Then Text2po.Text = tMat("Formula_Costo_Postes")
        If tMat("Formula_Pcio_Postes") <> "" Then Text2po_p.Text = tMat("Formula_Pcio_Postes")
        If tMat("Formula_Costo_Vigas") <> "" Then Text2vg.Text = tMat("Formula_Costo_Vigas")
        If tMat("Formula_Pcio_Vigas") <> "" Then Text2vg_p.Text = tMat("Formula_Pcio_Vigas")
        If tMat("Formula_Costo_Perfil") <> "" Then Text2Pe.Text = tMat("Formula_Costo_Perfil")
        If tMat("Formula_Pcio_Perfil") <> "" Then Text2Pe_P.Text = tMat("Formula_Pcio_Perfil")
        If tMat("Formula_Costo_VigasPte") <> "" Then Text2vp.Text = tMat("Formula_Costo_VigasPte")
        If tMat("Formula_Pcio_VigasPte") <> "" Then Text2vp_p.Text = tMat("Formula_Pcio_VigasPte")
        If tMat("Formula_Costo_Hormigon") <> "" Then Text2he.Text = tMat("Formula_Costo_Hormigon")
        If tMat("Formula_Pcio_Hormigon") <> "" Then Text2he_p.Text = tMat("Formula_Pcio_Hormigon")
        If tMat("Formula_Costo_DT9") <> "" Then Text2T9.Text = tMat("Formula_Costo_DT9")
        If tMat("Formula_Costo_DT10") <> "" Then Text2T10.Text = tMat("Formula_Costo_DT10")
    
    End If
End Sub


Private Sub Form_Load()
    Set tMat = DB.OpenRecordset("MATERIALES")  '<<<
    Set tUni = DB.OpenRecordset("UNIDADES")
    Set tIt = DB.OpenRecordset("COSTOS_FORMULA_ITEMS")
    
    Limpiar
    
    Lleno tUni, Combo2, "IdUnidad"
    Lleno tIt, Combo3, "Descripcion"
    Lleno tIt, Combo3m, "Descripcion"
    Lleno tIt, Combo3c, "Descripcion"
    Lleno tIt, Combo3tm, "Descripcion"
    Lleno tIt, Combo3cr, "Descripcion"
    Lleno tIt, Combo3v, "Descripcion"
    Lleno tIt, Combo3mn, "Descripcion"
    Lleno tIt, Combo3vp, "Descripcion"
    Lleno tIt, Combo3he, "Descripcion"
    Lleno tIt, Combo3T9, "Descripcion"
    Lleno tIt, Combo3T10, "Descripcion"
    
    
    Combo4.Clear
    Combo4.AddItem "*": Combo4.AddItem "/": Combo4.AddItem "+": Combo4.AddItem "-"
    Combo4.AddItem "(": Combo4.AddItem ")"
    Combo4m.Clear
    Combo4m.AddItem "*": Combo4m.AddItem "/": Combo4m.AddItem "+": Combo4m.AddItem "-"
    Combo4m.AddItem "(": Combo4m.AddItem ")"
    Combo4c.Clear
    Combo4c.AddItem "*": Combo4c.AddItem "/": Combo4c.AddItem "+": Combo4c.AddItem "-"
    Combo4c.AddItem "(": Combo4c.AddItem ")"
    Combo4tm.Clear
    Combo4tm.AddItem "*": Combo4tm.AddItem "/": Combo4tm.AddItem "+": Combo4tm.AddItem "-"
    Combo4tm.AddItem "(": Combo4tm.AddItem ")"
    Combo4cr.Clear
    Combo4cr.AddItem "*": Combo4cr.AddItem "/": Combo4cr.AddItem "+": Combo4cr.AddItem "-"
    Combo4cr.AddItem "(": Combo4cr.AddItem ")"
    Combo4v.Clear
    Combo4v.AddItem "*": Combo4v.AddItem "/": Combo4v.AddItem "+": Combo4v.AddItem "-"
    Combo4v.AddItem "(": Combo4v.AddItem ")"
    Combo4mn.Clear
    Combo4mn.AddItem "*": Combo4mn.AddItem "/": Combo4mn.AddItem "+": Combo4mn.AddItem "-"
    Combo4mn.AddItem "(": Combo4mn.AddItem ")"
    Combo4vp.Clear
    Combo4vp.AddItem "*": Combo4vp.AddItem "/": Combo4vp.AddItem "+": Combo4vp.AddItem "-"
    Combo4vp.AddItem "(": Combo4vp.AddItem ")"
    Combo4he.Clear
    Combo4he.AddItem "*": Combo4he.AddItem "/": Combo4he.AddItem "+": Combo4he.AddItem "-"
    Combo4he.AddItem "(": Combo4he.AddItem ")"
    Combo4T9.Clear
    Combo4T9.AddItem "*": Combo4T9.AddItem "/": Combo4T9.AddItem "+": Combo4T9.AddItem "-"
    Combo4T9.AddItem "(": Combo4T9.AddItem ")"
    Combo4T10.Clear
    Combo4T10.AddItem "*": Combo4T10.AddItem "/": Combo4T10.AddItem "+": Combo4T10.AddItem "-"
    Combo4T10.AddItem "(": Combo4T10.AddItem ")"
        
    Permiso = qPermisos(ByVal gbNivel, "MAT02")
End Sub

Private Sub Grabar()
    If Combo1 = "(nuevo)" Then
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
    
'    On Error GoTo ErrorHandler
    DBEngine.BeginTrans
    If Combo1.Text = "(nuevo)" Then
        tMat.AddNew '<<<
    Else
        tMat.Index = "CODIGO" '<<<
        tMat.Seek "=", Combo1.Tag '<<<
        If Not tMat.NoMatch Then tMat.Edit      '<<<
    End If
    tMat("DESCRIPCION") = Trim(Text1.Text) '<<<
    If Combo2.Tag <> "" Then
        tMat("IDUNIDAD") = Combo2.Tag  '<<<
    Else
        tMat("IDUNIDAD") = Null
    End If
    If Text4 <> "" Then
        tMat("PCIO_COSTO") = Trim(Text4.Text) '<<<
    Else
        tMat("PCIO_COSTO") = Null
    End If
    'Columnas
    If Text2 <> "" Then
        tMat("FORMULA_COSTO") = Trim(Text2.Text) '<<<
    Else
        tMat("FORMULA_COSTO") = Null
    End If
    'Módulos
    If Text2m <> "" Then
        tMat("FORMULA_COSTO_MODULOS") = Trim(Text2m.Text) '<<<
    Else
        tMat("FORMULA_COSTO_MODULOS") = Null
    End If
    'Cenefas
    If Text2c <> "" Then
        tMat("FORMULA_COSTO_CENEFAS") = Trim(Text2c.Text) '<<<
    Else
        tMat("FORMULA_COSTO_CENEFAS") = Null
    End If
    If Text2c_p <> "" Then
        tMat("FORMULA_PCIO_CENEFAS") = Trim(Text2c_p.Text) '<<<
    Else
        tMat("FORMULA_PCIO_CENEFAS") = Null
    End If
    'Tapas módulos
    If Text2tm <> "" Then
        tMat("FORMULA_COSTO_TAPAMOD") = Trim(Text2tm.Text) '<<<
    Else
        tMat("FORMULA_COSTO_TAPAMOD") = Null
    End If
    If Text2tm_p <> "" Then
        tMat("FORMULA_PCIO_TAPAMOD") = Trim(Text2tm_p.Text) '<<<
    Else
        tMat("FORMULA_PCIO_TAPAMOD") = Null
    End If
    'Crucetas retención
    If Text2cr <> "" Then
        tMat("FORMULA_COSTO_CRUCRET") = Trim(Text2cr.Text) '<<<
    Else
        tMat("FORMULA_COSTO_CRUCRET") = Null
    End If
    If Text2cr_p <> "" Then
        tMat("FORMULA_PCIO_CRUCRET") = Trim(Text2cr_p.Text) '<<<
    Else
        tMat("FORMULA_PCIO_CRUCRET") = Null
    End If
    'Vínculos
    If Text2v <> "" Then
        tMat("FORMULA_COSTO_VINCULOS") = Trim(Text2v.Text) '<<<
    Else
        tMat("FORMULA_COSTO_VINCULOS") = Null
    End If
    If Text2v_p <> "" Then
        tMat("FORMULA_PCIO_VINCULOS") = Trim(Text2v_p.Text) '<<<
    Else
        tMat("FORMULA_PCIO_VINCULOS") = Null
    End If
    'Ménsulas
    If Text2mn <> "" Then
        tMat("FORMULA_COSTO_MENSULAS") = Trim(Text2mn.Text) '<<<
    Else
        tMat("FORMULA_COSTO_MENSULAS") = Null
    End If
    If Text2mn_p <> "" Then
        tMat("FORMULA_PCIO_MENSULAS") = Trim(Text2mn_p.Text) '<<<
    Else
        tMat("FORMULA_PCIO_MENSULAS") = Null
    End If
    'Barrales
    If Text2b <> "" Then
        tMat("FORMULA_COSTO_BARRALES") = Trim(Text2b.Text) '<<<
    Else
        tMat("FORMULA_COSTO_BARRALES") = Null
    End If
    'Dados
    If Text2d <> "" Then
        tMat("FORMULA_COSTO_DADOS") = Trim(Text2d.Text) '<<<
    Else
        tMat("FORMULA_COSTO_DADOS") = Null
    End If
    If Text2d_p <> "" Then
        tMat("FORMULA_PCIO_DADOS") = Trim(Text2d_p.Text) '<<<
    Else
        tMat("FORMULA_PCIO_DADOS") = Null
    End If
    'Plataformas
    If Text2p <> "" Then
        tMat("FORMULA_COSTO_PLATAF") = Trim(Text2p.Text) '<<<
    Else
        tMat("FORMULA_COSTO_PLATAF") = Null
    End If
    If Text2p_p <> "" Then
        tMat("FORMULA_PCIO_PLATAF") = Trim(Text2p_p.Text) '<<<
    Else
        tMat("FORMULA_PCIO_PLATAF") = Null
    End If
    'Anclajes
    If Text2a <> "" Then
        tMat("FORMULA_COSTO_ANCLAJES") = Trim(Text2a.Text) '<<<
    Else
        tMat("FORMULA_COSTO_ANCLAJES") = Null
    End If
    If Text2a_p <> "" Then
        tMat("FORMULA_PCIO_ANCLAJES") = Trim(Text2a_p.Text) '<<<
    Else
        tMat("FORMULA_PCIO_ANCLAJES") = Null
    End If
    'Bases
    If Text2bs <> "" Then
        tMat("FORMULA_COSTO_BASES") = Trim(Text2bs.Text) '<<<
    Else
        tMat("FORMULA_COSTO_BASES") = Null
    End If
    If Text2bs_p <> "" Then
        tMat("FORMULA_PCIO_BASES") = Trim(Text2bs_p.Text) '<<<
    Else
        tMat("FORMULA_PCIO_BASES") = Null
    End If
    'Lajas
    If Text2l <> "" Then
        tMat("FORMULA_COSTO_LAJAS") = Trim(Text2l.Text) '<<<
    Else
        tMat("FORMULA_COSTO_LAJAS") = Null
    End If
    If Text2l_p <> "" Then
        tMat("FORMULA_PCIO_LAJAS") = Trim(Text2l_p.Text) '<<<
    Else
        tMat("FORMULA_PCIO_LAJAS") = Null
    End If
    'Mojones
    If Text2mj <> "" Then
        tMat("FORMULA_COSTO_MOJONES") = Trim(Text2mj.Text) '<<<
    Else
        tMat("FORMULA_COSTO_MOJONES") = Null
    End If
    If Text2mj_p <> "" Then
        tMat("FORMULA_PCIO_MOJONES") = Trim(Text2mj_p.Text) '<<<
    Else
        tMat("FORMULA_PCIO_MOJONES") = Null
    End If
    'Pilares
    If Text2pi <> "" Then
        tMat("FORMULA_COSTO_PILARES") = Trim(Text2pi.Text) '<<<
    Else
        tMat("FORMULA_COSTO_PILARES") = Null
    End If
    If Text2pi_p <> "" Then
        tMat("FORMULA_PCIO_PILARES") = Trim(Text2pi_p.Text) '<<<
    Else
        tMat("FORMULA_PCIO_PILARES") = Null
    End If
    'Postes
    If Text2po <> "" Then
        tMat("FORMULA_COSTO_POSTES") = Trim(Text2po.Text) '<<<
    Else
        tMat("FORMULA_COSTO_POSTES") = Null
    End If
    If Text2po_p <> "" Then
        tMat("FORMULA_PCIO_POSTES") = Trim(Text2po_p.Text) '<<<
    Else
        tMat("FORMULA_PCIO_POSTES") = Null
    End If
    'Vigas
    If Text2vg <> "" Then
        tMat("FORMULA_COSTO_VIGAS") = Trim(Text2vg.Text) '<<<
    Else
        tMat("FORMULA_COSTO_VIGAS") = Null
    End If
    If Text2vg_p <> "" Then
        tMat("FORMULA_PCIO_VIGAS") = Trim(Text2vg_p.Text) '<<<
    Else
        tMat("FORMULA_PCIO_VIGAS") = Null
    End If
    'Perfiles
    If Text2Pe <> "" Then
        tMat("FORMULA_COSTO_PERFIL") = Trim(Text2Pe.Text) '<<<
    Else
        tMat("FORMULA_COSTO_PERFIL") = Null
    End If
    If Text2Pe_P <> "" Then
        tMat("FORMULA_PCIO_PERFIL") = Trim(Text2Pe_P.Text) '<<<
    Else
        tMat("FORMULA_PCIO_PERFIL") = Null
    End If
    'Vigas puente
    If Text2vp <> "" Then
        tMat("FORMULA_COSTO_VIGASPTE") = Trim(Text2vp.Text) '<<<
    Else
        tMat("FORMULA_COSTO_VIGASPTE") = Null
    End If
    If Text2vp_p <> "" Then
        tMat("FORMULA_PCIO_VIGASPTE") = Trim(Text2vp_p.Text) '<<<
    Else
        tMat("FORMULA_PCIO_VIGASPTE") = Null
    End If
    'Hormigón elaborado
    If Text2he <> "" Then
        tMat("FORMULA_COSTO_HORMIGON") = Trim(Text2he.Text) '<<<
    Else
        tMat("FORMULA_COSTO_HORMIGON") = Null
    End If
    If Text2he_p <> "" Then
        tMat("FORMULA_PCIO_HORMIGON") = Trim(Text2he_p.Text) '<<<
    Else
        tMat("FORMULA_PCIO_HORMIGON") = Null
    End If
    'Doble T - 9
    If Text2T9 <> "" Then
        tMat("FORMULA_COSTO_DT9") = Trim(Text2T9.Text) '<<<
    Else
        tMat("FORMULA_COSTO_DT9") = Null
    End If
    'Doble T - 10
    If Text2T10 <> "" Then
        tMat("FORMULA_COSTO_DT10") = Trim(Text2T10.Text) '<<<
    Else
        tMat("FORMULA_COSTO_DT10") = Null
    End If


    tMat.Update '<<<
    
    DBEngine.CommitTrans
    cmdCancel_Click
    Exit Sub
    
ErrorHandler:
    MsgBox "Operación anulada", 16
    DBEngine.Rollback
    cmdCancel_Click
    Exit Sub
End Sub

Private Sub Limpiar()
    fla = ""
    Combo1.Clear
    Combo2.Text = "": Combo2.Tag = ""
    Text1.Text = ""
    Text4.Text = ""
    
    LimpiarFormulas
    SSTab1.Enabled = False: SSTab1.Tab = 0
    cmdGuard.Enabled = False
    cmdCancel.Enabled = False
    cmdElim.Enabled = False
    Combo1.Enabled = True
End Sub


Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text1.Text = UCase(Text1.Text)
        If Text1.Text <> "" Then
            tMat.Index = "DESCRIPCION"       '<<<
            tMat.Seek "=", Trim(Text1.Text)  '<<<
            If Not tMat.NoMatch Then
                If Combo1.Text = "(nuevo)" Then
                    MsgBox "Ya existe !", 48 '<<<
                Else
                    If Trim(tMat("CODIGO")) = Trim(Combo1.Tag) Then
                        Combo2.SetFocus
                    Else
                        MsgBox "Ya existe !", 48 '<<<
                    End If
                End If
            Else
                Combo2.SetFocus
            End If
        End If
    End If
End Sub

Private Sub ValidarDatos()
    If Text1.Text = "" Then
        EncontroVal = 1
        Text1.SetFocus
        Exit Sub
    Else
        tMat.Index = "DESCRIPCION"       '<<<
        tMat.Seek "=", Trim(Text1.Text)  '<<<
        If Not tMat.NoMatch Then         '<<<
            If Combo1.Text = "(nuevo)" Then
                EncontroVal = 1
                Text1.Text = ""
                Text1.SetFocus
                Exit Sub
            Else
                If Trim(tMat("CODIGO")) <> Trim(Combo1.Tag) Then '<<<
                    EncontroVal = 1
                    Text1.Text = ""
                    Text1.SetFocus
                    Exit Sub
                End If
            End If
        End If
        If Combo2.Text <> "" Then
            Valido Me, "Unidades", "IdUnidad", Combo2.Text, "IdUnidad", Combo2
            If EncontroVal = 1 Then
                Combo2.Text = ""
                Combo2.Tag = ""
                Combo2.SetFocus
                Exit Sub
            End If
        Else
            Combo2.Tag = ""
        End If
    End If
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text3.SetFocus
    End If
End Sub


Private Sub Text2a_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text3a.SetFocus
    End If
End Sub


Private Sub Text2b_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text3b.SetFocus
    End If
End Sub


Private Sub Text2bs_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text3bs.SetFocus
    End If
End Sub


Private Sub Text2c_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text3c.SetFocus
    End If
End Sub


Private Sub Text2cr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text3cr.SetFocus
    End If
End Sub


Private Sub Text2d_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text3d.SetFocus
    End If
End Sub


Private Sub Text2he_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text3he.SetFocus
    End If
End Sub


Private Sub Text2l_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text3l.SetFocus
    End If
End Sub


Private Sub Text2m_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text3m.SetFocus
    End If
End Sub


Private Sub Text2mj_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text3mj.SetFocus
    End If
End Sub


Private Sub Text2mn_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text3mn.SetFocus
    End If
End Sub


Private Sub Text2p_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text3p.SetFocus
    End If
End Sub


Private Sub Text2Pe_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text3Pe.SetFocus
    End If
End Sub


Private Sub Text2pi_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text3pi.SetFocus
    End If
End Sub


Private Sub Text2po_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text3po.SetFocus
    End If
End Sub


Private Sub Text2T10_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text3T10.SetFocus
    End If

End Sub

Private Sub Text2T9_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text3T9.SetFocus
    End If
End Sub

Private Sub Text2tm_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text3tm.SetFocus
    End If
End Sub


Private Sub Text2v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text3v.SetFocus
    End If
End Sub


Private Sub Text2vg_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text3vg.SetFocus
    End If
End Sub


Private Sub Text2vp_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text3vp.SetFocus
    End If
End Sub


Private Sub Text3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If cmdUp.Enabled = True Then cmdUp.SetFocus
    End If
End Sub


Private Sub Text3a_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If cmdUpA.Enabled = True Then cmdUpA.SetFocus
    End If
End Sub


Private Sub Text3c_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If cmdUpC.Enabled = True Then cmdUpC.SetFocus
    End If
End Sub


Private Sub Text3cr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If cmdUpCr.Enabled = True Then cmdUpCr.SetFocus
    End If
End Sub


Private Sub Text3d_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If cmdUpD.Enabled = True Then cmdUpD.SetFocus
    End If
End Sub


Private Sub Text3he_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If cmdUpHe.Enabled = True Then cmdUpHe.SetFocus
    End If
End Sub


Private Sub Text3m_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If cmdUpM.Enabled = True Then cmdUpM.SetFocus
    End If
End Sub


Private Sub Text3mn_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If cmdUpMn.Enabled = True Then cmdUpMn.SetFocus
    End If
End Sub


Private Sub Text3p_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If cmdUpP.Enabled = True Then cmdUpP.SetFocus
    End If
End Sub


Private Sub Text3T10_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If cmdUpT10.Enabled = True Then cmdUpT10.SetFocus
    End If

End Sub

Private Sub Text3T9_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If cmdUpT9.Enabled = True Then cmdUpT9.SetFocus
    End If
End Sub

Private Sub Text3tm_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If cmdUpTm.Enabled = True Then cmdUpTm.SetFocus
    End If
End Sub


Private Sub Text3v_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If cmdUpV.Enabled = True Then cmdUpV.SetFocus
    End If
End Sub


Private Sub Text3vg_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If cmdUpVg.Enabled = True Then cmdUpVg.SetFocus
    End If
End Sub


Private Sub Text3vp_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If cmdUpVp.Enabled = True Then cmdUpVp.SetFocus
    End If
End Sub


Private Sub Text4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text4) Then
            cmdAdd.SetFocus
        Else
            Text4 = ""
        End If
    End If
End Sub




