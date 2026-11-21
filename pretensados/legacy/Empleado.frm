VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form Empleados 
   Appearance      =   0  'Flat
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   7275
   ClientLeft      =   2130
   ClientTop       =   2055
   ClientWidth     =   7515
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
   HelpContextID   =   250
   Icon            =   "Empleado.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7275
   ScaleWidth      =   7515
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command3D3 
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
      Left            =   3840
      Picture         =   "Empleado.frx":058A
      Style           =   1  'Graphical
      TabIndex        =   44
      ToolTipText     =   "Borrar"
      Top             =   6480
      Width           =   690
   End
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   2400
      Picture         =   "Empleado.frx":0B14
      Style           =   1  'Graphical
      TabIndex        =   43
      ToolTipText     =   "Guardar los cambios"
      Top             =   6480
      Width           =   690
   End
   Begin VB.CommandButton Command3D2 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   3120
      Picture         =   "Empleado.frx":0B95
      Style           =   1  'Graphical
      TabIndex        =   42
      ToolTipText     =   "Cancelar las modificaciones"
      Top             =   6480
      Width           =   690
   End
   Begin VB.CommandButton cmdPrint 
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
      Left            =   4560
      Picture         =   "Empleado.frx":0E9F
      Style           =   1  'Graphical
      TabIndex        =   41
      ToolTipText     =   "Imprimir"
      Top             =   6480
      Width           =   690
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
      Left            =   6000
      MaxLength       =   20
      TabIndex        =   16
      Text            =   "Text10"
      Top             =   4680
      Width           =   1095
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
      Left            =   4080
      MaxLength       =   20
      TabIndex        =   15
      Text            =   "Text9"
      Top             =   4680
      Width           =   1095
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
      Left            =   2040
      MaxLength       =   20
      TabIndex        =   14
      Text            =   "Text8"
      Top             =   4680
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      Appearance      =   0  'Flat
      Caption         =   "&Hijos"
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
      Left            =   6000
      Picture         =   "Empleado.frx":18A1
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   3600
      Width           =   1215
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
      Left            =   5040
      MaxLength       =   20
      TabIndex        =   12
      Text            =   "Text7"
      Top             =   3840
      Width           =   615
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
      Left            =   1080
      Sorted          =   -1  'True
      TabIndex        =   11
      Text            =   "Combo6"
      Top             =   3840
      Width           =   2895
   End
   Begin VB.ComboBox Combo5 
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
      Left            =   1080
      Sorted          =   -1  'True
      TabIndex        =   10
      Text            =   "Combo5"
      Top             =   3240
      Width           =   2895
   End
   Begin VB.TextBox Text5 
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
      TabIndex        =   20
      Text            =   "Text5"
      Top             =   5880
      Width           =   6135
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Baja"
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
      TabIndex        =   18
      Top             =   5520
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
      Left            =   5040
      MaxLength       =   20
      TabIndex        =   7
      Text            =   "Text3"
      Top             =   2400
      Width           =   2175
   End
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
      Left            =   5040
      MaxLength       =   20
      TabIndex        =   9
      Text            =   "Text6"
      Top             =   2880
      Width           =   2175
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
      Left            =   1080
      Sorted          =   -1  'True
      TabIndex        =   6
      Text            =   "Combo4"
      Top             =   2400
      Width           =   2895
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
      TabIndex        =   3
      Text            =   "Text2"
      Top             =   1680
      Width           =   6135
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
      Left            =   1080
      MaxLength       =   20
      TabIndex        =   4
      Text            =   "Text4"
      Top             =   2040
      Width           =   2895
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
      Left            =   1080
      Sorted          =   -1  'True
      TabIndex        =   8
      Text            =   "Combo3"
      Top             =   2880
      Width           =   2895
   End
   Begin VB.ComboBox Combo2 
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
      Left            =   5880
      TabIndex        =   2
      Text            =   "Combo2"
      Top             =   1200
      Width           =   1335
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
      Left            =   1080
      MaxLength       =   50
      TabIndex        =   1
      Text            =   "Text1"
      Top             =   1200
      Width           =   3975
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
      Left            =   1680
      Sorted          =   -1  'True
      TabIndex        =   0
      Text            =   "Combo1"
      Top             =   240
      Width           =   4455
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   5040
      TabIndex        =   5
      Top             =   2040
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
      Left            =   1080
      TabIndex        =   17
      Top             =   5520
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
   Begin MSMask.MaskEdBox DateText3 
      Height          =   300
      Left            =   6120
      TabIndex        =   19
      Top             =   5520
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
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   0
      Top             =   0
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
   End
   Begin VB.Shape Shape1 
      BorderColor     =   &H00800000&
      Height          =   735
      Left            =   120
      Shape           =   4  'Rounded Rectangle
      Top             =   4440
      Width           =   7215
   End
   Begin VB.Label Label20 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Zapatos"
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
      Left            =   5280
      TabIndex        =   40
      Top             =   4680
      Width           =   585
   End
   Begin VB.Label Label19 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Pantalón"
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
      Left            =   3360
      TabIndex        =   39
      Top             =   4680
      Width           =   630
   End
   Begin VB.Label Label18 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Camisa"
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
      TabIndex        =   38
      Top             =   4680
      Width           =   510
   End
   Begin VB.Label Label17 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Talles ---->"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   360
      TabIndex        =   37
      Top             =   4680
      Width           =   930
   End
   Begin VB.Label Label16 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Cant. Hijos"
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
      TabIndex        =   36
      Top             =   3840
      Width           =   765
   End
   Begin VB.Label Label15 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Est. Civil"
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
      Top             =   3840
      Width           =   600
   End
   Begin VB.Label Label14 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "A.F.J.P."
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
      TabIndex        =   34
      Top             =   3240
      Width           =   555
   End
   Begin VB.Label Label13 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Motivo Baja"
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
      Left            =   150
      TabIndex        =   33
      Top             =   5880
      Width           =   840
   End
   Begin VB.Label Label12 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Fec. Egreso"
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
      TabIndex        =   32
      Top             =   5520
      Width           =   855
   End
   Begin VB.Label Label9 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Fec. Ingr."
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
      TabIndex        =   31
      Top             =   5520
      Width           =   675
   End
   Begin VB.Label Label8 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Fec. Nac."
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
      TabIndex        =   30
      Top             =   2040
      Width           =   705
   End
   Begin VB.Label Label7 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Nro. Doc."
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
      TabIndex        =   29
      Top             =   2400
      Width           =   690
   End
   Begin VB.Label Label11 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Nro. CUIL"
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
      TabIndex        =   28
      Top             =   2880
      Width           =   705
   End
   Begin VB.Label Label10 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo Doc."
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
      TabIndex        =   27
      Top             =   2400
      Width           =   705
   End
   Begin VB.Label Label6 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Dirección"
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
      TabIndex        =   26
      Top             =   1680
      Width           =   675
   End
   Begin VB.Label Label5 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Teléfono"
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
      TabIndex        =   25
      Top             =   2040
      Width           =   630
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "O. Social"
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
      TabIndex        =   24
      Top             =   2880
      Width           =   645
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Turno"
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
      Left            =   5280
      TabIndex        =   23
      Top             =   1200
      Width           =   420
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00800000&
      X1              =   7200
      X2              =   240
      Y1              =   840
      Y2              =   840
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Nombre"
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
      TabIndex        =   22
      Top             =   1200
      Width           =   555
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
      Left            =   1080
      TabIndex        =   21
      Top             =   240
      Width           =   495
   End
End
Attribute VB_Name = "Empleados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Tabla As Recordset
Dim TipD As Recordset
Dim OSoc As Recordset
Dim AF As Recordset
Dim ECiv As Recordset
Dim Turno As Recordset
Dim Impre As Recordset
Dim Snp As Recordset
Dim Qry As QueryDef

Dim Permiso As String
Private Sub Alta()
    Command3D1.Enabled = True
    Command3D2.Enabled = True
    Command3D3.Enabled = False
    Combo1.Enabled = False
    Combo1.Text = "(nuevo)"
    '-----------------------------------------------------
    Text1.SetFocus '<<<
End Sub

Private Sub Check1_Click()
    If Check1.Value = 0 Then
        BorroFechaL DateText3
        Text5 = ""
        DateText3.Enabled = False
        Text5.Enabled = False
        If Command3D1.Enabled = True Then Command3D1.SetFocus
    Else
        Text5.Enabled = True
        DateText3.Enabled = True
        DateText3.SetFocus
    End If
End Sub

Private Sub cmdPrint_Click()
    If InStr(Permiso, "I") = 0 Then
        MsgBox "No tiene autorización para Imprimir", vbCritical
        Exit Sub
    End If
    
    IM.Execute "Delete * from IMPRESION"
    Set Impre = IM.OpenRecordset("Impresion")
    Set Snp = Nothing
    Set Qry = DB.QueryDefs("Informe Empleados")
    Qry!B = "N"
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveFirst
        Do Until Snp.EOF
            Impre.AddNew
            If Snp("Turno") = "T1" Then Impre(0) = "1º TURNO"
            If Snp("Turno") = "T2" Then Impre(0) = "2º TURNO"
            If Snp("Turno") = "T3" Then Impre(0) = "3º TURNO"
            If Snp("Turno") = "T4" Then Impre(0) = "4º TURNO"
            If Snp("Turno") = "T5" Then Impre(0) = "5º TURNO"
            Impre(1) = Snp("Empleados.Descripcion")
            Impre(2) = Snp("Domicilio")
            Impre(3) = Snp("Telefono")
            Impre.Update
            Snp.MoveNext
        Loop
        Listado "Empleado", CrystalReport1
    End If
End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo1.Text = "" Then
            Alta
            Command1.Enabled = False
            Exit Sub
        End If
        BCombo Me, Combo1, "Empleados", "DESCRIPCION", "CODIGO", 2, "", Tabla
        If Combo1.Tag <> "" Then
            TraigoDatos
            Command1.Enabled = True
            Command3D2.SetFocus
        End If
    End If
End Sub

Private Sub Combo2_GotFocus()
    Foco Combo2
End Sub


Private Sub Combo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
      '  If Combo2.ListIndex >= 0 Then Text2.SetFocus
        BCombo Me, Combo2, "Turnos", "DESCRIPCION", "CODIGO", 2, "", Turno
        If Combo2.Tag <> "" Then Text2.SetFocus
    End If
End Sub


Private Sub Combo3_GotFocus()
    Foco Combo3
End Sub

Private Sub Combo3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3 <> "" Then
            BCombo Me, Combo3, "Obra Social", "DESCRIPCION", "CODIGO", 2, "", OSoc
            If Combo3.Tag <> "" Then Text6.SetFocus
        Else
            Text6.SetFocus
        End If
    End If
End Sub


Private Sub Combo4_GotFocus()
    Foco Combo4
End Sub


Private Sub Combo4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo4 <> "" Then
            BCombo Me, Combo4, "Tipo Documento", "DESCRIPCION", "CODIGO", 2, "", TipD
            If Combo4.Tag <> "" Then Text3.SetFocus
        Else
            Text3.SetFocus
        End If
    End If
End Sub


Private Sub Combo5_GotFocus()
    Foco Combo5
End Sub


Private Sub Combo5_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3 <> "" Then
            BCombo Me, Combo5, "AFJP", "DESCRIPCION", "CODIGO", 2, "", AF
            If Combo5.Tag <> "" Then Combo6.SetFocus
        Else
            Combo6.SetFocus
        End If
    End If
End Sub


Private Sub Combo6_GotFocus()
    Foco Combo6
End Sub


Private Sub Combo6_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo6 <> "" Then
            BCombo Me, Combo6, "Estado Civil", "DESCRIPCION", "CODIGO", 2, "", ECiv
            If Combo6.Tag <> "" Then Text7.SetFocus
        Else
            Text7.SetFocus
        End If
    End If
End Sub


Private Sub Command1_Click()
    Hijos.IntText1 = Combo1.Tag
    Hijos.Text1 = Text1
    Hijos.Show 1
End Sub

Private Sub Command3D1_Click()
    EncontroVal = 0
    ValidoDatos
    If EncontroVal = 0 Then Grabo
End Sub

Private Sub Command3D2_Click()
    Limpio
    Combo1.SetFocus
End Sub

Private Sub Command3D3_Click()
    If InStr(Permiso, "B") = 0 Then
        MsgBox "No tiene autorización para dar de Baja", vbCritical
        Exit Sub
    End If
    
    EncontroVal = 0
    Verifico
    If EncontroVal = 0 Then
        res = MsgBox("¿ Confirma el borrado ?", 36)
        If res = 6 Then
            On Error GoTo ErrorHandlerB
            DBEngine.BeginTrans
            DB.Execute ("Delete * from EMPLEADOS where CODIGO = " & Combo1.Tag)
            DBEngine.CommitTrans
            Command3D2_Click
        Else
            Exit Sub
        End If
    Else
        MsgBox "No puede eliminarse !", 16
    End If
    Exit Sub
    
ErrorHandlerB:
    MsgBox "Operación Anulada", 16
    DBEngine.Rollback
    Command3D2_Click
    Exit Sub
End Sub

Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText1 = "__/__/____" Then
            Combo4.SetFocus
        Else
            If IsDate(DateText1) Then
                Combo4.SetFocus
            Else
                BorroFechaL DateText1
            End If
        End If
    End If
End Sub


Private Sub DateText2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText2 = "__/__/____" Then
            If Command3D1.Enabled = True Then Command3D1.SetFocus
        Else
            If IsDate(DateText2) Then
                If Command3D1.Enabled = True Then Command3D1.SetFocus
            Else
                BorroFechaL DateText2
            End If
        End If
    End If
End Sub


Private Sub DateText3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText3 <> "__/__/____" Then
            If IsDate(DateText3) Then
                Text5.SetFocus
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
    Else
        If Combo1.Enabled = True Then Combo1.SetFocus
    End If
End Sub

Private Sub Form_Load()
    Me.Caption = "Personal"
    Set Tabla = DB.OpenRecordset("EMPLEADOS")  '<<<
    Set OSoc = DB.OpenRecordset("OBRA SOCIAL")
    Set AF = DB.OpenRecordset("AFJP")
    Set ECiv = DB.OpenRecordset("ESTADO CIVIL")
    Set TipD = DB.OpenRecordset("TIPO DOCUMENTO")
    Set Turno = DB.OpenRecordset("TURNOS")
    Limpio

    Lleno Turno, Combo2, "Descripcion"
    Lleno OSoc, Combo3, "Descripcion"
    Lleno TipD, Combo4, "Descripcion"
    Lleno AF, Combo5, "Descripcion"
    Lleno ECiv, Combo6, "Descripcion"
    
    Permiso = qPermisos(ByVal gbNivel, "PER01")
End Sub

Private Sub Grabo()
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
    
    On Error GoTo ErrorHandler
    DBEngine.BeginTrans
    If Combo1.Text = "(nuevo)" Then
        Tabla.AddNew '<<<
    Else
        Tabla.Index = "CODIGO" '<<<
        Tabla.Seek "=", Combo1.Tag '<<<
        If Not Tabla.NoMatch Then Tabla.Edit      '<<<
    End If
    Tabla("DESCRIPCION") = Trim(Text1) '<<<
    Tabla("TURNO") = Combo2.Tag
    Tabla("DOMICILIO") = Trim(Text2)
    Tabla("TELEFONO") = Trim(Text4)
    If IsDate(DateText1) Then
        Tabla("FEC-NACIM") = DateText1
    Else
        Tabla("FEC-NACIM") = Null
    End If
    If Combo4.Tag <> "" Then Tabla("TIPO-DOC") = Combo4.Tag
    Tabla("NRO-DOC") = Text3
    If Combo3.Tag <> "" Then Tabla("OBRA-SOCIAL") = Combo3.Tag
    Tabla("CUIL") = Text6
    If Combo5.Tag <> "" Then Tabla("AFJP") = Combo5.Tag
    If Combo6.Tag <> "" Then Tabla("EST-CIVIL") = Combo6.Tag
    If IsNumeric(Text7) Then Tabla("HIJOS") = Text7
    Tabla("TALLE-CAMISA") = Text8
    Tabla("TALLE-PANTALON") = Text9
    Tabla("TALLE-ZAPATO") = Text10
    If IsDate(DateText2) Then
        Tabla("FEC-INGRESO") = DateText2
    Else
        Tabla("FEC-INGRESO") = Null
    End If
    If Check1.Value = 0 Then
        Tabla("BAJA") = "N"
        Tabla("FEC-EGRESO") = Null
        Tabla("MOTIVO-BAJA") = Null
    Else
        Tabla("BAJA") = "S"
        If IsDate(DateText3) Then Tabla("FEC-EGRESO") = DateText3
        If Text5 <> "" Then Tabla("MOTIVO-BAJA") = Text5
    End If
    Tabla.Update '<<<
    DBEngine.CommitTrans
    Command3D2_Click
    Exit Sub
    
ErrorHandler:
    MsgBox "Operación anulada", 16
    DBEngine.Rollback
    Command3D2_Click
    Exit Sub
End Sub

Private Sub Limpio()
    Combo1.Clear
    'Combo2.ListIndex = -1
    Combo2.Text = "": Combo2.Tag = ""
    Combo3.Text = "": Combo3.Tag = ""
    Combo4.Text = "": Combo4.Tag = ""
    Combo5.Text = "": Combo5.Tag = ""
    Combo6.Text = "": Combo6.Tag = ""
    Text1 = ""
    Text2 = ""
    Text3 = ""
    Text4 = ""
    Text5 = ""
    Text6 = ""
    Text7 = ""
    Text8 = ""
    Text9 = ""
    Text10 = ""
    BorroFechaL DateText1
    BorroFechaL DateText2
    BorroFechaL DateText3
    DateText3.Enabled = False
    Text5.Enabled = False
    Check1.Value = 0
    Command1.Enabled = False
    Command3D1.Enabled = False
    Command3D2.Enabled = False
    Command3D3.Enabled = False
    Combo1.Enabled = True
End Sub


Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text1.Text = UCase(Text1.Text)
        If Text1.Text <> "" Then
            Tabla.Index = "DESCRIPCION"       '<<<
            Tabla.Seek "=", Trim(Text1.Text)  '<<<
            If Not Tabla.NoMatch Then
                If Combo1.Text = "(nuevo)" Then
                    MsgBox "Ya existe !", 48 '<<<
                Else
                    If Trim(Tabla("CODIGO")) = Trim(Combo1.Tag) Then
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

Private Sub TraigoDatos()
    Combo1.Enabled = False
    Command3D1.Enabled = True
    Command3D2.Enabled = True
    Command3D3.Enabled = True
    '-------------------------------------------------------
    'Traer Campos <<<
    Tabla.Index = "Codigo"
    Tabla.Seek "=", Combo1.Tag
    If Not Tabla.NoMatch Then
        If Tabla("DESCRIPCION") <> "" Then Text1 = Tabla("DESCRIPCION")
        Traigo Me, Turno, "Codigo", Tabla("TURNO"), "Descripcion", Combo2
        If Tabla("DOMICILIO") <> "" Then Text2 = Tabla("DOMICILIO")
        If Tabla("TELEFONO") <> "" Then Text4 = Tabla("TELEFONO")
        If IsDate(Tabla("FEC-NACIM")) Then DateText1 = Tabla("FEC-NACIM")
        Traigo Me, TipD, "Codigo", Tabla("TIPO-DOC"), "Descripcion", Combo4
        If Tabla("NRO-DOC") <> "" Then Text3 = Tabla("NRO-DOC")
        Traigo Me, OSoc, "Codigo", Tabla("OBRA-SOCIAL"), "Descripcion", Combo3
        If Tabla("CUIL") <> "" Then Text6 = Tabla("CUIL")
        Traigo Me, AF, "Codigo", Tabla("AFJP"), "Descripcion", Combo5
        Traigo Me, ECiv, "Codigo", Tabla("EST-CIVIL"), "Descripcion", Combo6
        If Tabla("HIJOS") <> "" Then Text7 = Tabla("HIJOS")
        If Tabla("TALLE-CAMISA") <> "" Then Text8 = Tabla("TALLE-CAMISA")
        If Tabla("TALLE-PANTALON") <> "" Then Text9 = Tabla("TALLE-PANTALON")
        If Tabla("TALLE-ZAPATO") <> "" Then Text10 = Tabla("TALLE-ZAPATO")
        If IsDate(Tabla("FEC-INGRESO")) Then DateText2 = Tabla("FEC-INGRESO")
        If IsDate(Tabla("FEC-EGRESO")) Then DateText3 = Tabla("FEC-EGRESO")
        If Tabla("MOTIVO-BAJA") <> "" Then Text5 = Tabla("MOTIVO-BAJA")
        Check1.Value = IIf(Tabla("BAJA") = "S", 1, 0)
        DateText3.Enabled = IIf(Tabla("BAJA") = "S", True, False)
        Text5.Enabled = IIf(Tabla("BAJA") = "S", True, False)
    End If
End Sub

Private Sub ValidoDatos()
    If Text1.Text = "" Then
        EncontroVal = 1
        Text1.SetFocus
        Exit Sub
    Else
        Tabla.Index = "DESCRIPCION"       '<<<
        Tabla.Seek "=", Trim(Text1.Text)  '<<<
        If Not Tabla.NoMatch Then         '<<<
            If Combo1.Text = "(nuevo)" Then
                EncontroVal = 1
                Text1.Text = ""
                Text1.SetFocus
                Exit Sub
            Else
                If Trim(Tabla("CODIGO")) <> Trim(Combo1.Tag) Then '<<<
                    EncontroVal = 1
                    Text1.Text = ""
                    Text1.SetFocus
                    Exit Sub
                End If
            End If
        End If
        Valido Me, Turno, "Descripcion", Combo2.Text, "Codigo", Combo2
        If EncontroVal = 1 Then
            Combo2.Text = "": Combo2.Tag = ""
            Combo2.SetFocus
            Exit Sub
        End If
        If DateText1 <> "__/__/____" Then
            If Not IsDate(DateText1) Then
                EncontroVal = 1
                BorroFechaL DateText1
                DateText1.SetFocus
                Exit Sub
            End If
        End If
        If Combo4.Text <> "" Then
            Valido Me, TipD, "Descripcion", Combo4.Text, "Codigo", Combo4
            If EncontroVal = 1 Then
                Combo4.Text = "": Combo4.Tag = ""
                Combo4.SetFocus
                Exit Sub
            End If
        End If
        If Combo3.Text <> "" Then
            Valido Me, OSoc, "Descripcion", Combo3.Text, "Codigo", Combo3
            If EncontroVal = 1 Then
                Combo3.Text = "": Combo3.Tag = ""
                Combo3.SetFocus
                Exit Sub
            End If
        End If
        If Combo5.Text <> "" Then
            Valido Me, AF, "Descripcion", Combo5.Text, "Codigo", Combo5
            If EncontroVal = 1 Then
                Combo5.Text = "": Combo5.Tag = ""
                Combo5.SetFocus
                Exit Sub
            End If
        End If
        If Combo6.Text <> "" Then
            Valido Me, ECiv, "Descripcion", Combo6.Text, "Codigo", Combo6
            If EncontroVal = 1 Then
                Combo6.Text = "": Combo6.Tag = ""
                Combo6.SetFocus
                Exit Sub
            End If
        End If
        If Text7 <> "" Then
            If Not IsNumeric(Text7) Then
                EncontroVal = 1
                Text7 = ""
                Text7.SetFocus
                Exit Sub
            End If
        End If
        If DateText2 <> "__/__/____" Then
            If Not IsDate(DateText2) Then
                EncontroVal = 1
                BorroFechaL DateText2
                DateText2.SetFocus
                Exit Sub
            End If
        End If
        If Check1.Value = 0 Then
            BorroFechaL DateText3
            Text5 = ""
        Else
            If IsDate(DateText3) Then
                If DateValue(DateText3) < DateValue(DateText2) Then
                    EncontroVal = 1
                    BorroFechaL DateText3
                    DateText3.SetFocus
                    Exit Sub
                End If
            Else
                EncontroVal = 1
                BorroFechaL DateText3
                DateText3.SetFocus
                Exit Sub
            End If
        End If
    End If
End Sub

Private Sub Verifico()

End Sub


Private Sub Text10_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        DateText2.SetFocus
    End If
End Sub


Private Sub Text2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text4.SetFocus
    End If
End Sub


Private Sub Text3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Combo3.SetFocus
    End If
End Sub


Private Sub Text4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        DateText1.SetFocus
    End If
End Sub


Private Sub Text5_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Command3D1.Enabled = True Then Command3D1.SetFocus
    End If
End Sub


Private Sub Text6_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Combo5.SetFocus
    End If
End Sub


Private Sub Text7_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text7) Then
            Text8.SetFocus
        Else
            Text7 = ""
        End If
    End If
End Sub


Private Sub Text8_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text9.SetFocus
    End If
End Sub


Private Sub Text9_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text10.SetFocus
    End If
End Sub


