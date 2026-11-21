VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form FactPrv 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Facturas de Proveedores"
   ClientHeight    =   8310
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7560
   Icon            =   "FactPrv.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8310
   ScaleWidth      =   7560
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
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
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   4440
      MaxLength       =   50
      TabIndex        =   21
      Text            =   "0.00"
      Top             =   4800
      Width           =   705
   End
   Begin VB.TextBox Text18 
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
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   5160
      MaxLength       =   50
      TabIndex        =   22
      Text            =   "0.00"
      Top             =   4800
      Width           =   1425
   End
   Begin VB.CommandButton Command3D2 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   2955
      Picture         =   "FactPrv.frx":23D2
      Style           =   1  'Graphical
      TabIndex        =   30
      ToolTipText     =   "Cancelar las modificaciones"
      Top             =   7560
      Width           =   810
   End
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   2115
      Picture         =   "FactPrv.frx":26DC
      Style           =   1  'Graphical
      TabIndex        =   29
      ToolTipText     =   "Guardar los cambios"
      Top             =   7560
      Width           =   810
   End
   Begin VB.CommandButton Command3D3 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   3795
      Picture         =   "FactPrv.frx":275D
      Style           =   1  'Graphical
      TabIndex        =   31
      ToolTipText     =   "Borrar"
      Top             =   7560
      Width           =   810
   End
   Begin VB.TextBox Text17 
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
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   5160
      MaxLength       =   50
      TabIndex        =   25
      Text            =   "0.00"
      Top             =   5685
      Width           =   1425
   End
   Begin VB.TextBox Text11 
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
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   5160
      MaxLength       =   50
      TabIndex        =   23
      Text            =   "0.00"
      Top             =   5115
      Width           =   1425
   End
   Begin VB.TextBox Text14 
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
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   5160
      MaxLength       =   50
      TabIndex        =   20
      Text            =   "0.00"
      Top             =   4480
      Width           =   1425
   End
   Begin VB.TextBox Text16 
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
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   5160
      MaxLength       =   50
      TabIndex        =   24
      Text            =   "0.00"
      Top             =   5400
      Width           =   1425
   End
   Begin VB.CheckBox Check3 
      Caption         =   "Movimiento Interno"
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   4680
      TabIndex        =   1
      Top             =   480
      Width           =   2415
   End
   Begin VB.TextBox Text10 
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
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   5160
      MaxLength       =   50
      TabIndex        =   18
      Text            =   "0.00"
      Top             =   4200
      Width           =   1425
   End
   Begin VB.TextBox Text13 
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
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   4440
      MaxLength       =   50
      TabIndex        =   19
      Text            =   "0.00"
      Top             =   4480
      Width           =   705
   End
   Begin VB.CheckBox Check2 
      Caption         =   "Inversiones"
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   1680
      TabIndex        =   13
      Top             =   4320
      Width           =   1335
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Left            =   1680
      MaxLength       =   50
      TabIndex        =   27
      Text            =   "Text3"
      Top             =   6600
      Width           =   4935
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
      ForeColor       =   &H00008000&
      Height          =   315
      Left            =   1680
      Locked          =   -1  'True
      TabIndex        =   14
      Text            =   "Text8"
      Top             =   4800
      Width           =   480
   End
   Begin VB.TextBox Text7 
      Height          =   285
      Left            =   1680
      MaxLength       =   50
      TabIndex        =   28
      Text            =   "Text7"
      Top             =   6960
      Width           =   4935
   End
   Begin VB.CommandButton Command3D4 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   4635
      Picture         =   "FactPrv.frx":2CE7
      Style           =   1  'Graphical
      TabIndex        =   32
      ToolTipText     =   "Consultar"
      Top             =   7560
      Width           =   810
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   1680
      MaxLength       =   5
      TabIndex        =   16
      Text            =   "Text1"
      ToolTipText     =   "Nro. impreso de la factura"
      Top             =   5160
      Width           =   1275
   End
   Begin VB.TextBox Text12 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   1680
      MaxLength       =   10
      TabIndex        =   17
      Text            =   "Text12"
      ToolTipText     =   "Nro. impreso de la factura"
      Top             =   5520
      Width           =   1275
   End
   Begin VB.ComboBox Combo3 
      Appearance      =   0  'Flat
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   2235
      Sorted          =   -1  'True
      TabIndex        =   15
      Text            =   "Combo3"
      Top             =   4800
      Width           =   735
   End
   Begin VB.TextBox Text15 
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
      Left            =   5160
      MaxLength       =   50
      TabIndex        =   26
      Text            =   "0.00"
      Top             =   6000
      Width           =   1425
   End
   Begin VB.TextBox IntText1 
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
      ForeColor       =   &H000000FF&
      Height          =   285
      Left            =   1560
      TabIndex        =   0
      Text            =   "0"
      ToolTipText     =   "Número Interno"
      Top             =   480
      Width           =   1095
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   1680
      TabIndex        =   10
      ToolTipText     =   "Fecha de la factura"
      Top             =   3840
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
   Begin MSMask.MaskEdBox DateText2 
      Height          =   300
      Left            =   3600
      TabIndex        =   11
      ToolTipText     =   "Fecha de vencimiento"
      Top             =   3840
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
   Begin VB.Frame Frame3 
      Caption         =   "    Datos del Proveedor    "
      Height          =   2535
      Left            =   360
      TabIndex        =   38
      Top             =   1080
      Width           =   6855
      Begin VB.TextBox Text9 
         Height          =   285
         Left            =   2040
         MaxLength       =   50
         TabIndex        =   3
         Text            =   "Text9"
         Top             =   360
         Width           =   4455
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Varios"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1200
         TabIndex        =   2
         Top             =   360
         Width           =   855
      End
      Begin VB.ComboBox Combo2 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1200
         Sorted          =   -1  'True
         TabIndex        =   8
         Text            =   "Combo2"
         Top             =   1920
         Width           =   2655
      End
      Begin VB.ComboBox Combo1 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1200
         Sorted          =   -1  'True
         TabIndex        =   4
         Text            =   "Combo1"
         Top             =   720
         Width           =   5295
      End
      Begin VB.TextBox Text5 
         Height          =   285
         Left            =   4560
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   7
         Text            =   "Text5"
         Top             =   1560
         Width           =   1935
      End
      Begin VB.TextBox Text4 
         Height          =   285
         Left            =   1200
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   6
         Text            =   "Text4"
         Top             =   1560
         Width           =   2655
      End
      Begin VB.TextBox Text2 
         Height          =   285
         Left            =   1200
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   5
         Text            =   "Text2"
         Top             =   1200
         Width           =   5295
      End
      Begin VB.TextBox Text6 
         Height          =   285
         Left            =   4560
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   9
         Text            =   "Text6"
         Top             =   1920
         Width           =   1935
      End
      Begin VB.Label Label7 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Razón"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   360
         TabIndex        =   45
         Top             =   390
         Width           =   465
      End
      Begin VB.Label Label5 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fax"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   4080
         TabIndex        =   44
         Top             =   1560
         Width           =   255
      End
      Begin VB.Label Label6 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Teléfono"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   360
         TabIndex        =   43
         Top             =   1560
         Width           =   630
      End
      Begin VB.Label Label8 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Dirección"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   360
         TabIndex        =   42
         Top             =   1200
         Width           =   675
      End
      Begin VB.Label Label11 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "CUIT"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   4080
         TabIndex        =   41
         Top             =   1920
         Width           =   375
      End
      Begin VB.Label Label9 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "I.V.A."
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   360
         TabIndex        =   40
         Top             =   1920
         Width           =   390
      End
      Begin VB.Label Label10 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Social"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   360
         TabIndex        =   39
         Top             =   600
         Width           =   435
      End
   End
   Begin MSMask.MaskEdBox DateText3 
      Height          =   300
      Left            =   5520
      TabIndex        =   12
      ToolTipText     =   "Fecha de recepción"
      Top             =   3840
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
   Begin VB.Label Label24 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "% IVA 27"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   3720
      TabIndex        =   58
      Top             =   4800
      Width           =   645
   End
   Begin VB.Label Label23 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Fec.Rec."
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   4800
      TabIndex        =   57
      Top             =   3840
      Width           =   660
   End
   Begin VB.Label Label22 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Cptos. no Grav."
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   3720
      TabIndex        =   56
      Top             =   5640
      Width           =   1110
   End
   Begin VB.Label Label20 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Percepción IVA"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   3720
      TabIndex        =   55
      Top             =   5400
      Width           =   1110
   End
   Begin VB.Label Label18 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Percepción IIBB"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   3720
      TabIndex        =   54
      Top             =   5160
      Width           =   1155
   End
   Begin VB.Label Label17 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "% IVA 21"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   3720
      TabIndex        =   53
      Top             =   4485
      Width           =   645
   End
   Begin VB.Label Label16 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Sub Total $"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   3720
      TabIndex        =   52
      Top             =   4200
      Width           =   825
   End
   Begin VB.Label Label15 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Cbte."
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   960
      TabIndex        =   51
      Top             =   6600
      Width           =   375
   End
   Begin VB.Label Label13 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Detalle"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   960
      TabIndex        =   50
      Top             =   6960
      Width           =   495
   End
   Begin VB.Label Label12 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Total $"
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
      Left            =   3720
      TabIndex        =   49
      Top             =   6000
      Width           =   615
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   960
      TabIndex        =   48
      Top             =   4800
      Width           =   315
   End
   Begin VB.Label Label21 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Sucursal"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   960
      TabIndex        =   47
      Top             =   5160
      Width           =   615
   End
   Begin VB.Label Label19 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Número"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   960
      TabIndex        =   46
      Top             =   5520
      Width           =   555
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "- NUEVA FACTURA -"
      BeginProperty Font 
         Name            =   "Fixedsys"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   225
      Left            =   5400
      TabIndex        =   37
      Top             =   120
      Visible         =   0   'False
      Width           =   2040
   End
   Begin VB.Label Label28 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Nro. Int.:"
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
      Left            =   720
      TabIndex        =   36
      Top             =   480
      Width           =   780
   End
   Begin VB.Label Label14 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "< 0 = Nueva >"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   3000
      TabIndex        =   35
      Top             =   480
      Width           =   1020
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   960
      TabIndex        =   34
      Top             =   3840
      Width           =   450
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Fec.Vto."
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   2880
      TabIndex        =   33
      Top             =   3840
      Width           =   600
   End
End
Attribute VB_Name = "FactPrv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Prov As Recordset
Dim TIva As Recordset
Dim Factura As Recordset
Dim CC As Recordset
Dim Contador As Recordset

Dim Permiso As String
Private Sub Alta()
    Command3D1.Enabled = True
    Command3D2.Enabled = True
    Command3D3.Enabled = False
    Command3D4.Enabled = False
    Label1.Visible = True
    '-----------------------------------------------------
    'Combo1.SetFocus '<<<
    Check1.SetFocus
End Sub

Private Sub DatosPrv()
 '---------- ANTES ----------
 '   If Check1.Value = 0 Then
        Prov.Index = "Codigo"
        Prov.Seek "=", Combo1.Tag
        If Not Prov.NoMatch Then
            If Prov("Direccion") <> "" Then Text2 = Prov("Direccion")
            If Prov("Telefono") <> "" Then Text4 = Prov("Telefono")
            If Prov("Fax") <> "" Then Text5 = Prov("Fax")
            Traigo Me, TIva, "Codigo", Prov("Iva"), "Descripcion", Combo2
            If Prov("Cuit") <> "" Then Text6 = Prov("Cuit")
            Check3.Value = IIf(Prov("Mov_int") = "S", 1, 0)
        End If
  '  Else
  '      Text9 = Factura("Razon-Social")
  '      Traigo Me, TIva, "Codigo", Factura("Iva"), "Descripcion", Combo2
  '      If Factura("Cuit") <> "" Then Text6 = Factura("Cuit")
  '  End If
End Sub

Private Sub Grabar()
    'Primero me fijo el saldo
    'para ver si puede modificarla
    If Label1.Visible = True Then
        If InStr(Permiso, "A") = 0 Then
            MsgBox "No tiene autorización para dar de Alta", vbCritical
            Exit Sub
        End If
        
        puede = "SI"
    Else
        If InStr(Permiso, "M") = 0 Then
            MsgBox "No tiene autorización para Modificar", vbCritical
            Exit Sub
        End If
        
        CC.Index = "Deuda+Doc"
        CC.Seek "=", IntText1.Text, "FAP"
        If Not CC.NoMatch Then
            If CDbl(CC("Creditos")) = CDbl(CC("Saldo")) Then
                puede = "SI"
            Else
                'Ya tiene pagos asociados
                puede = "NO"
            End If
        End If
    End If

'    On Error GoTo ErrorHandler
    DBEngine.BeginTrans
    If IntText1.Text = 0 Then
        'Contador------------------------
        Contador.MoveFirst
        X = Contador("Ultimo")
        X = X + 1
        Contador.Edit
        Contador("Ultimo") = X
        Contador.Update
        IntText1.Text = X
        '--------------------------------
        Factura.AddNew
        Factura("Nro-Int") = IntText1   '<<<
        'Cabecera <<< --------------------------
        If Check1.Value = 0 Then
            Factura("Tipo-Prv") = Null
            Factura("Razon-Social") = Null
            Factura("Iva") = Null
            Factura("Cuit") = Null
        Else
            Factura("Tipo-Prv") = "V"
            Factura("Razon-Social") = Text9
            Factura("Iva") = Combo2.Tag
            Factura("Cuit") = Text6
        End If
        If Check3.Value = 0 Then
            Factura("Mov_Int") = "N"
        Else
            Factura("Mov_Int") = "S"
        End If
        Factura("Proveedor") = Trim(Combo1.Tag)
        If IsDate(DateText1) Then
            Factura("Fecha") = DateText1
        Else
            Factura("Fecha") = Null
        End If
        If IsDate(DateText2) Then
            Factura("Fecha-Vto") = DateText2
        Else
            Factura("Fecha-Vto") = Null
        End If
        If IsDate(DateText3) Then
            Factura("Fecha_Recep") = DateText3
        Else
            Factura("Fecha_Recep") = Null
        End If
        Factura("Letra") = Combo3.Text
        Factura("Sucursal") = Text1
        Factura("Nro-Fac") = Text12
        Factura("Comprobante") = Text3
        Factura("Detalle") = Text7
        Factura("Inversiones") = IIf(Check2.Value = 1, "S", "N")
        Factura("Doc") = "FAP"
        Factura("Importe-Total") = CDbl(Text10)
        Factura("Porc-Iva") = CDbl(Text13)
        Factura("Importe-Iva") = CDbl(Text14)
        Factura("Porc-Iva27") = CDbl(Text19)
        Factura("Importe-Iva27") = CDbl(Text18)
        Factura("Importe-Neto") = CDbl(Text15)
        Factura("Percep_IIBB") = CDbl(Text11)
        Factura("Percep_IVA") = CDbl(Text16)
        Factura("Cptos_No_Grav") = CDbl(Text17)
        Factura.Update  '<<<
    Else
        Factura.Index = "Nro-Int"    '<<<
        Factura.Seek "=", Trim(IntText1)     '<<<
        Factura.Edit '<<<
        'Cabecera <<< --------------------------
        If Check1.Value = 0 Then
            Factura("Tipo-Prv") = Null
            Factura("Razon-Social") = Null
            Factura("Iva") = Null
            Factura("Cuit") = Null
        Else
            Factura("Tipo-Prv") = "V"
            Factura("Razon-Social") = Text9
            Factura("Iva") = Combo2.Tag
            Factura("Cuit") = Text6
        End If
        If Check3.Value = 0 Then
            Factura("Mov_Int") = "N"
        Else
            Factura("Mov_Int") = "S"
        End If
        Factura("Proveedor") = Trim(Combo1.Tag)
        If IsDate(DateText1) Then
            Factura("Fecha") = DateText1
        Else
            Factura("Fecha") = Null
        End If
        If IsDate(DateText2) Then
            Factura("Fecha-Vto") = DateText2
        Else
            Factura("Fecha-Vto") = Null
        End If
        If IsDate(DateText3) Then
            Factura("Fecha_Recep") = DateText3
        Else
            Factura("Fecha_Recep") = Null
        End If
       
        Factura("Letra") = Combo3.Text
        Factura("Sucursal") = Text1
        Factura("Nro-Fac") = Text12
        Factura("Comprobante") = Text3
        Factura("Detalle") = Text7
        Factura("Inversiones") = IIf(Check2.Value = 1, "S", "N")
        Factura("Doc") = "FAP"
        If puede = "SI" Then
            'Si no fue pagada se puede modificar
            Factura("Importe-Total") = CDbl(Text10)
            Factura("Porc-Iva") = CDbl(Text13)
            Factura("Importe-Iva") = CDbl(Text14)
            Factura("Porc-Iva27") = CDbl(Text19)
            Factura("Importe-Iva27") = CDbl(Text18)
            Factura("Importe-Neto") = CDbl(Text15)
        End If
        Factura.Update  '<<<
    End If
    
    'Cta. Cte. <<< ---------------------------------------------
    If Label1.Visible = True Then
        CC.AddNew
        CC("Nro-Deuda") = Trim(IntText1.Text)
    Else
        CC.Index = "Deuda+Doc"
        CC.Seek "=", IntText1.Text, "FAP"
        CC.Edit
    End If
    CC("Tipo-Prv") = IIf(Check1.Value = 0, Null, "V")
    CC("Proveedor") = Combo1.Tag
    If IsDate(DateText1) Then
        CC("Fecha") = DateText1
    Else
        CC("Fecha") = Null
    End If
    If IsDate(DateText3) Then
        CC("Fecha_Recep") = DateText3
    Else
        CC("Fecha_Recep") = Null
    End If
   
    CC("Doc") = "FAP"
    If puede = "SI" Then
        CC("Creditos") = CDbl(Text15)
        CC("Importe") = CDbl(Text15)
        CC("Saldo") = CDbl(Text15)
    End If
    If Check3.Value = 0 Then
        CC("Mov_Int") = "N"
    Else
        CC("Mov_Int") = "S"
    End If
      
    CC.Update
    
    DBEngine.CommitTrans
    MsgBox "Factura Nº: " & IntText1, 64
    '------------------- <Fin> ---------------------------
    Command3D2_Click
    Exit Sub

ErrorHandler:
    MsgBox "Operación Anulada", 16
    DBEngine.Rollback
    Command3D2_Click
    Exit Sub
End Sub

Private Sub Limpiar()
    Label1.Visible = False
    IntText1.Locked = False: IntText1.Text = 0
    Text1.Text = ""
    Text2.Text = ""
    Text3.Text = ""
    Text4.Text = ""
    Text5.Text = ""
    Text6.Text = ""
    Text7.Text = ""
    Text8.Text = ""
    Text9.Text = ""
    Text10.Text = ADecimal(gbSepDec, 0)
    Text12.Text = ""
    Text13.Text = ADecimal(gbSepDec, 0)
    Text14.Text = ADecimal(gbSepDec, 0)
    Text15.Text = ADecimal(gbSepDec, 0)
    Text11.Text = ADecimal(gbSepDec, 0)
    Text16.Text = ADecimal(gbSepDec, 0)
    Text17.Text = ADecimal(gbSepDec, 0)
    Text18.Text = ADecimal(gbSepDec, 0)
    Text19.Text = ADecimal(gbSepDec, 0)
    Check1.Value = 0
    Check2.Value = 0
    Check3.Value = 0
    Combo1.Clear: Combo1.Text = "": Combo1.Tag = ""
    Combo2.Text = "": Combo2.Tag = ""
    Combo3.Text = "": Combo3.Tag = ""
    BorroFechaL DateText1
    BorroFechaL DateText2
    BorroFechaL DateText3
    '-------------------------------
    Command3D1.Enabled = False
    Command3D2.Enabled = False
    Command3D3.Enabled = False
    Command3D4.Enabled = True
End Sub


Private Sub TraigoDatos()
    Command3D1.Enabled = True
    Command3D2.Enabled = True
    Command3D3.Enabled = True
    Command3D4.Enabled = False
    '-------------------------------------------------------
    'Campos <<<
    IntText1 = Factura("Nro-Int")
    Traigo Me, Prov, "Codigo", Factura("Proveedor"), "Razon-Social", Combo1
    Check1.Value = IIf(Factura("Tipo-Prv") = "V", 1, 0)
    DatosPrv
    If IsDate(Factura("Fecha")) Then DateText1 = Format(Factura("Fecha"), "dd/mm/yyyy")
    If IsDate(Factura("Fecha-Vto")) Then DateText2 = Format(Factura("Fecha-Vto"), "dd/mm/yyyy")
    If IsDate(Factura("Fecha_Recep")) Then DateText3 = Format(Factura("Fecha_Recep"), "dd/mm/yyyy")
    If Factura("Importe-Total") <> "" Then Text10.Text = Format(Factura("Importe-Total"), "Fixed")
    If Factura("Porc-Iva") <> "" Then Text13.Text = Format(Factura("Porc-Iva"), "Fixed")
    If Factura("Importe-Iva") <> "" Then Text14.Text = Format(Factura("Importe-Iva"), "Fixed")
    If Factura("Porc-Iva27") <> "" Then Text19.Text = Format(Factura("Porc-Iva27"), "Fixed")
    If Factura("Importe-Iva27") <> "" Then Text18.Text = Format(Factura("Importe-Iva27"), "Fixed")
    If Factura("Importe-Neto") <> "" Then Text15.Text = Format(Factura("Importe-Neto"), "Fixed")
    If Factura("Percep_IIBB") <> "" Then Text11.Text = Format(Factura("Percep_IIBB"), "Fixed")
    If Factura("Percep_IVA") <> "" Then Text16.Text = Format(Factura("Percep_IVA"), "Fixed")
    If Factura("Cptos_No_Grav") <> "" Then Text17.Text = Format(Factura("Cptos_No_Grav"), "Fixed")
    If Factura("Letra") <> "" Then
        Combo3.Text = Factura("Letra")
        Combo3.Tag = Factura("Letra")
    End If
    If Factura("Sucursal") <> "" Then Text1.Text = Format(Factura("Sucursal"), "0000")
    If Factura("Nro-Fac") <> "" Then Text12.Text = Format$(Factura("Nro-Fac"), "00000000")
    If Factura("Comprobante") <> "" Then Text3.Text = Factura("Comprobante")
    If Factura("Detalle") <> "" Then Text7.Text = Factura("Detalle")
    If Factura("Doc") <> "" Then Text8.Text = Factura("Doc")
    Check2.Value = IIf(Factura("Inversiones") = "S", 1, 0)
    Check3.Value = IIf(Factura("Mov_Int") = "S", 1, 0)
    'Si tiene algún pago no la puede borrar
    CC.Index = "Deuda+Doc"
    CC.Seek "=", IntText1.Text, "FAP"
    If Not CC.NoMatch Then
        If CC("Saldo") <> CC("Importe") Then Command3D3.Enabled = False
    End If
    'Si no es FAP
    If Factura("Doc") <> "FAP" Then
        Command3D1.Enabled = False
        Command3D3.Enabled = False
    End If
End Sub

Private Sub ValidoDatos()
    If Check1.Value = 0 Then
        Valido Me, Prov, "Razon-Social", Combo1.Text, "Codigo", Combo1
        If EncontroVal = 1 Then
            Combo1.Text = ""
            Combo1.Tag = ""
            Combo1.SetFocus
            Exit Sub
        End If
    Else
        If Text9 = "" Then
            EncontroVal = 1
            Text9.SetFocus
            Exit Sub
        End If
    End If
    'If Combo3.Text <> "A" And Combo3.Text <> "B" And Combo3.Text <> "C" And Combo3.Text <> "X" Then
    If Combo3.Text <> "A" And Combo3.Text <> "B" And Combo3.Text <> "C" Then
        EncontroVal = 1
        Combo3.Text = ""
        Combo3.SetFocus
        Exit Sub
    End If
    If Not IsNumeric(Text1) Then
        EncontroVal = 1
        Text1 = ""
        Text1.SetFocus
        Exit Sub
    End If
    If Not IsNumeric(Text12) Then
        EncontroVal = 1
        Text12 = ""
        Text12.SetFocus
        Exit Sub
    Else
        If Check1.Value = 0 And Val(Text12) = 0 Then
            EncontroVal = 1
            Text12.SetFocus
            Exit Sub
        End If
    End If
    If Not IsDate(DateText1) Then
        BorroFechaL DateText1
        EncontroVal = 1
        DateText1.SetFocus
        Exit Sub
    End If
    If Not IsDate(DateText2) Then
        BorroFechaL DateText2
        EncontroVal = 1
        DateText2.SetFocus
        Exit Sub
    Else
        If DateValue(DateText2) < DateValue(DateText1) Then
            EncontroVal = 1
            BorroFechaL DateText2
            DateText2.SetFocus
            Exit Sub
        End If
    End If
    If Not IsDate(DateText3) Then
        BorroFechaL DateText3
        EncontroVal = 1
        DateText3.SetFocus
        Exit Sub
    Else
        If DateValue(DateText3) < DateValue(DateText1) Then
            EncontroVal = 1
            BorroFechaL DateText3
            DateText3.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub Verifico()
    Factura.Index = "Nro-Int"
    Factura.Seek "=", IntText1
    If Not Factura.NoMatch Then
'        If Factura("Estado") <> "P" Then
'            EncontroVal = 1
'            MsgBox "La orden tiene artículos entregados. No puede borrarse", vbCritical
'            Exit Sub
'        End If
    End If
End Sub

Private Sub Check1_Click()
    If Check1.Value = 1 Then
        '------ antes -------
'        Combo1.Clear : Combo1.Text = "VARIOS" : Combo1.Enabled = False
'        BCombo(Me, Combo1, "Proveedores", "Razon-Social", "Codigo", 2, "", Prov) '<<<
'        Text2 = "": Text4 = "": Text5 = ""
'        Combo2.Enabled = True
'        Text9.Locked = False: Text6.Locked = False
'        Text9.SetFocus
        '--------------------
        Text9.Locked = True
        Combo2.Enabled = False
        Text9.Locked = True: Text6.Locked = True
        Combo1.Enabled = True
        Combo1.SetFocus
    Else
        Text9 = ""
        Combo1.Enabled = True
        Combo2.Enabled = False
        Text9.Locked = True: Text6.Locked = True
        Combo1.SetFocus
    End If
End Sub

Private Sub Check1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Check1.Value = 1 Then
            Combo1.Clear: Combo1.Text = "": Combo1.Tag = ""
            Text9.SetFocus
        Else
            Text9 = ""
            Combo1.SetFocus
        End If
    End If
End Sub


Private Sub Check2_Click()
'    Combo3.SetFocus
End Sub

Private Sub Check2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Combo3.SetFocus
    End If
End Sub


Private Sub Combo1_GotFocus()
    Foco Combo1
End Sub


Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo1, "Proveedores", "Razon-Social", "Codigo", 2, "", Prov
        If Combo1.Tag <> "" Then
            DatosPrv
            If Check1.Value = 1 Then Text9 = Combo1.Text
            DateText1.SetFocus
        End If
    End If
End Sub





Private Sub Combo2_GotFocus()
    Foco Combo2
End Sub


Private Sub Combo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo2, "Iva", "Descripcion", "Codigo", 2, "", TIva
        If Combo2.Tag <> "" Then Text6.SetFocus
    End If
End Sub


Private Sub Combo3_GotFocus()
    Foco Combo3
End Sub


Private Sub Combo3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Combo3.Text <> "" Then
'            If Combo3.Text = "A" Or Combo3.Text = "B" Or Combo3.Text = "C" Or Combo3.Text = "X" Then
            If Combo3.Text = "A" Or Combo3.Text = "B" Or Combo3.Text = "C" Then
                Combo3.Tag = Combo3.Text
                Text1.SetFocus
            Else
                Combo3.Text = ""
                Combo3.Tag = ""
            End If
        End If
    End If
End Sub







Private Sub Command3D1_Click()
    EncontroVal = 0
    ValidoDatos
    If EncontroVal = 0 Then Grabar
End Sub


Private Sub Command3D2_Click()
    Limpiar
    IntText1.SetFocus
End Sub

Private Sub Command3D3_Click()
    If InStr(Permiso, "B") = 0 Then
        MsgBox "No tiene autorización para Borrar", vbCritical
        Exit Sub
    End If
    
    EncontroVal = 0
    Verifico
    If EncontroVal = 0 Then
        res = MsgBox("¿ Confirma borrar la Factura ?", 36)
        If res = 6 Then
            On Error GoTo ErrorHandlerB
            DBEngine.BeginTrans
            'Borro Cabecera y Cta.Cte. (no hay ítems)
            DB.Execute "Delete * from [FACTURAS PRV] where [NRO-INT] = " & IntText1
            DB.Execute "Delete * from [CTA CTE PRV] where DOC = 'FAP' and [NRO-DEUDA] = " & IntText1
            DBEngine.CommitTrans
            Command3D2_Click
        Else
            Exit Sub
        End If
    Else
        MsgBox "No puede eliminarse", 16
    End If
    Exit Sub
    
ErrorHandlerB:
    MsgBox "Operación Anulada", 16
    DBEngine.Rollback
    Command3D2_Click
    Exit Sub
End Sub


Private Sub Command3D4_Click()
    gOC = 0
    BusqFacP.Show 1
    If gOC > 0 Then
        IntText1 = gOC
        IntText1_KeyPress (13)
    End If
End Sub


Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText1 <> "" Then
            If IsDate(DateText1) Then
                DateText2.SetFocus
            Else
                BorroFechaL DateText1
            End If
        End If
    End If
End Sub


Private Sub DateText2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText2 <> "" Then
            If IsDate(DateText2) Then
                If DateValue(DateText2) < DateValue(DateText1) Then
                    BorroFechaL DateText2
                Else
                    DateText3.SetFocus
                End If
            Else
                BorroFechaL DateText2
            End If
        End If
    End If
End Sub





Private Sub DateText3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText3 <> "" Then
            If IsDate(DateText3) Then
                If DateValue(DateText3) < DateValue(DateText1) Then
                    BorroFechaL DateText3
                Else
                    Check2.SetFocus
                End If
            Else
                BorroFechaL DateText3
            End If
        End If
    End If
End Sub


Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Consultar", vbCritical
        Unload Me
    End If
End Sub

Private Sub Form_Load()
    Set Prov = DB.OpenRecordset("Proveedores")
    Set TIva = DB.OpenRecordset("Iva")
    Set Factura = DB.OpenRecordset("Facturas Prv")
    Set Contador = DB.OpenRecordset("Contador Fact Prv")
    Set CC = DB.OpenRecordset("Cta Cte Prv")
    Limpiar
    Lleno TIva, Combo2, "Descripcion"
    'Combo3.AddItem "A": Combo3.AddItem "B": Combo3.AddItem "C": Combo3.AddItem "X"
    Combo3.AddItem "A": Combo3.AddItem "B": Combo3.AddItem "C"
    Permiso = qPermisos(ByVal gbNivel, "PRV02")
End Sub

Private Sub IntText1_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub IntText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(IntText1) Then
            Factura.Index = "Nro-Int"
            Factura.Seek "=", IntText1
            If Factura.NoMatch Then
                IntText1.Text = 0
                IntText1.Locked = True
                Text8 = "FAP"
                Alta
                Exit Sub
            Else
                IntText1.Locked = True
                Label1.Visible = False
                TraigoDatos
                Command3D2.SetFocus
            End If
        Else
            IntText1 = 0
        End If
    End If
End Sub









Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text1) Then
            Text1 = Format(Text1, "00000")  'antes 0000
            Text12.SetFocus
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
            If CDbl(Text10) <= 0 Then
                Text10 = ADecimal(gbSepDec, 0)
            Else
                Text10.Text = ADecimal(gbSepDec, Text10.Text)
                Text13.SetFocus
            End If
        Else
            Text10 = ADecimal(gbSepDec, 0)
        End If
    End If
End Sub


Private Sub Text11_GotFocus()
    Text11.SelStart = 0
    Text11.SelLength = Len(Text11)
End Sub

Private Sub Text11_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text11 = "" Then Text11 = 0
        If IsNumeric(Text11) Then
            Text11.Text = ADecimal(gbSepDec, Text11.Text)
            Text15.Text = ADecimal(gbSepDec, CDbl(Text10.Text) + CDbl(Text14.Text) + CDbl(Text11.Text) + CDbl(Text16.Text) + CDbl(Text17.Text) + CDbl(Text18.Text))
            Text16.SetFocus
        Else
            Text11 = ADecimal(gbSepDec, 0)
        End If
    End If
End Sub


Private Sub Text12_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text12 = Format(Text12, "00000000")
        'Miro si existe
        If Check1.Value = 0 Then
            Factura.Index = "Doc+Nro-Fac"
            Factura.Seek "=", "FAP", Combo1.Tag, Combo3.Text, Text1, Text12
            If Factura.NoMatch Then
                Text13.SetFocus
            Else
                MsgBox "Ya existe!", vbCritical
                Text12 = ""
            End If
        Else
            Text13.SetFocus
        End If
    End If
End Sub


Private Sub Text13_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub Text13_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Not IsNumeric(Text13) Then
            Text13 = ADecimal(gbSepDec, 0)
        Else
            If CDbl(Text13.Text) > 100 Then
                Text13.Text = ADecimal(gbSepDec, 0)
            Else
                Text13.Text = ADecimal(gbSepDec, Text13.Text)
                t = CDbl(Text10.Text) * CDbl(Text13.Text) / 100
                Text14.Text = ADecimal(gbSepDec, t)
                
                If Text19.Text = "" Then
                    Text19.Text = ADecimal(gbSepDec, 0)
                Else
                    Text19.Text = ADecimal(gbSepDec, Text19.Text)
            '        G = CDbl(Text10.Text) * CDbl(Text19.Text) / 100
            '        Text18.Text = ADecimal(gbSepDec, G)
                End If
                
                If Text11.Text = "" Then Text11.Text = ADecimal(gbSepDec, 0)
                If Text16.Text = "" Then Text16.Text = ADecimal(gbSepDec, 0)
                If Text17.Text = "" Then Text17.Text = ADecimal(gbSepDec, 0)
                
                Text15.Text = ADecimal(gbSepDec, t + CDbl(Text10) + CDbl(Text11) + CDbl(Text16) + CDbl(Text17) + CDbl(Text18.Text))
                                
                Text14.SetFocus
            End If
        End If
    End If
End Sub


Private Sub Text14_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub Text14_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text14.Text) Then
            Text19.SetFocus
        End If
    End If
End Sub

Private Sub Text15_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub Text15_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text15) Then
            Text15.Text = ADecimal(gbSepDec, Text15.Text)
            Text3.SetFocus
        Else
            Text15 = ADecimal(gbSepDec, 0)
        End If
    End If
End Sub


Private Sub Text16_GotFocus()
    Text16.SelStart = 0
    Text16.SelLength = Len(Text16)
End Sub

Private Sub Text16_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text16.Text = "" Then Text16.Text = 0
        If IsNumeric(Text16.Text) Then
            Text16.Text = ADecimal(gbSepDec, Text16.Text)
            Text15.Text = ADecimal(gbSepDec, CDbl(Text10) + CDbl(Text14) + CDbl(Text11) + CDbl(Text16) + CDbl(Text17) + CDbl(Text18.Text))
            Text17.SetFocus
        Else
            Text16.Text = ADecimal(gbSepDec, 0)
        End If
    End If
End Sub


Private Sub Text17_GotFocus()
    Text17.SelStart = 0
    Text17.SelLength = Len(Text17)
End Sub

Private Sub Text17_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text17.Text = "" Then Text17.Text = 0
        If IsNumeric(Text17.Text) Then
            Text17.Text = ADecimal(gbSepDec, Text17.Text)
            Text15.Text = ADecimal(gbSepDec, CDbl(Text10) + CDbl(Text14) + CDbl(Text11) + CDbl(Text16) + CDbl(Text17) + CDbl(Text18.Text))
        Else
            Text17.Text = ADecimal(gbSepDec, 0)
        End If
    End If
End Sub


Private Sub Text18_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub Text18_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text18.Text = "" Then Text18.Text = ADecimal(gbSepDec, o)
        If IsNumeric(Text18.Text) Then
            If Text11.Text = "" Then Text11.Text = ADecimal(gbSepDec, 0)
            If Text16.Text = "" Then Text16.Text = ADecimal(gbSepDec, 0)
            If Text17.Text = "" Then Text17.Text = ADecimal(gbSepDec, 0)
                
            Text15.Text = ADecimal(gbSepDec, CDbl(Text14.Text) + CDbl(Text10) + CDbl(Text11) + CDbl(Text16) + CDbl(Text17) + CDbl(Text18.Text))
            Text11.SetFocus
        Else
            Text18.Text = ADecimal(gbSepDec, 0)
        End If
    End If
End Sub

Private Sub Text19_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub Text19_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Not IsNumeric(Text19.Text) Then
            Text19.Text = ADecimal(gbSepDec, 0)
        Else
            If CDbl(Text19.Text) > 100 Then
                Text19.Text = ADecimal(gbSepDec, 0)
            Else
                Text19.Text = ADecimal(gbSepDec, Text19.Text)
'                t = CDbl(Text10.Text) * CDbl(Text19.Text) / 100
'                Text18.Text = ADecimal(gbSepDec, t)
                
'                If Text11.Text = "" Then Text11.Text = ADecimal(gbSepDec, 0)
'                If Text16.Text = "" Then Text16.Text = ADecimal(gbSepDec, 0)
'                If Text17.Text = "" Then Text17.Text = ADecimal(gbSepDec, 0)
                
'                Text15.Text = ADecimal(gbSepDec, CDbl(Text14.Text) + CDbl(Text10) + CDbl(Text11) + CDbl(Text16) + CDbl(Text17) + CDbl(Text18.Text))
                                
                Text18.SetFocus
            End If
        End If
    End If

End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text7.SetFocus
    End If
End Sub


Private Sub Text6_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        DateText1.SetFocus
    End If
End Sub


Private Sub Text7_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Command3D1.Enabled = True Then Command3D1.SetFocus
    End If
End Sub


Private Sub Text9_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text9 <> "" Then
            Text9 = UCase(Text9)
            Combo2.SetFocus
        End If
    End If
End Sub


