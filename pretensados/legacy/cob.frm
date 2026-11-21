VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form Cob 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cob"
   ClientHeight    =   7275
   ClientLeft      =   30
   ClientTop       =   330
   ClientWidth     =   9780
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
   Icon            =   "cob.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7275
   ScaleWidth      =   9780
   Begin VB.Frame Frame3D2 
      Height          =   3135
      Left            =   120
      TabIndex        =   17
      Top             =   4080
      Width           =   9495
      Begin VB.Frame Panel1 
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   1095
         Left            =   120
         TabIndex        =   23
         Top             =   720
         Visible         =   0   'False
         Width           =   9255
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
            Left            =   6840
            TabIndex        =   28
            Text            =   "0.00"
            Top             =   480
            Width           =   1212
         End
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
            Left            =   120
            Sorted          =   -1  'True
            TabIndex        =   24
            Text            =   "Combo1"
            Top             =   480
            Width           =   2052
         End
         Begin VB.TextBox IntText2 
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
            TabIndex        =   25
            Text            =   "0"
            Top             =   480
            Width           =   1095
         End
         Begin VB.TextBox Text444 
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
            MaxLength       =   18
            TabIndex        =   26
            Text            =   "Text4"
            Top             =   480
            Width           =   2055
         End
         Begin VB.CommandButton Command5 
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
            Height          =   492
            Left            =   8160
            TabIndex        =   29
            Top             =   360
            Width           =   975
         End
         Begin MSMask.MaskEdBox DateText2 
            Height          =   300
            Left            =   5640
            TabIndex        =   27
            ToolTipText     =   "Rango de fechas a mostrar"
            Top             =   480
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   327680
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
         Begin VB.Label Label12 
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
            ForeColor       =   &H00FFFFFF&
            Height          =   192
            Left            =   120
            TabIndex        =   34
            Top             =   240
            Width           =   516
         End
         Begin VB.Label Label11 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Cheque #"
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
            Height          =   195
            Left            =   2280
            TabIndex        =   33
            Top             =   240
            Width           =   705
         End
         Begin VB.Label Label10 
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
            ForeColor       =   &H00FFFFFF&
            Height          =   195
            Left            =   3480
            TabIndex        =   32
            Top             =   240
            Width           =   1020
         End
         Begin VB.Label Label3 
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
            ForeColor       =   &H00FFFFFF&
            Height          =   195
            Left            =   5640
            TabIndex        =   31
            Top             =   240
            Width           =   645
         End
         Begin VB.Label Label6 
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
            ForeColor       =   &H00FFFFFF&
            Height          =   195
            Left            =   6840
            TabIndex        =   30
            Top             =   240
            Width           =   525
         End
      End
      Begin VB.CommandButton Command3 
         Appearance      =   0  'Flat
         Caption         =   "&Eliminar"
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
         Left            =   8040
         TabIndex        =   4
         Top             =   1080
         Width           =   1215
      End
      Begin VB.CommandButton Command2 
         Appearance      =   0  'Flat
         Caption         =   "&Agregar"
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
         Left            =   8040
         TabIndex        =   35
         Top             =   480
         Width           =   1215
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
         Left            =   3120
         MaxLength       =   20
         TabIndex        =   9
         Text            =   "Text1"
         Top             =   2520
         Width           =   2775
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
         Height          =   615
         Left            =   7920
         TabIndex        =   10
         Top             =   2280
         Width           =   1332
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
         Left            =   1080
         MaxLength       =   15
         TabIndex        =   8
         Text            =   "Text3"
         Top             =   2520
         Width           =   1215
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
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   6360
         Locked          =   -1  'True
         TabIndex        =   18
         TabStop         =   0   'False
         Text            =   "0.00"
         Top             =   2400
         Width           =   1455
      End
      Begin MSDBGrid.DBGrid DBGrid2 
         Height          =   1935
         Left            =   120
         OleObjectBlob   =   "cob.frx":030A
         TabIndex        =   21
         Top             =   240
         Width           =   7695
      End
      Begin VB.Label Label1 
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
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   6120
         TabIndex        =   22
         Top             =   2400
         Width           =   90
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
         Left            =   2520
         TabIndex        =   14
         Top             =   2520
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
         Left            =   240
         TabIndex        =   16
         Top             =   2520
         Width           =   735
      End
   End
   Begin VB.Frame Frame3D1 
      Height          =   3615
      Left            =   120
      TabIndex        =   15
      Top             =   480
      Visible         =   0   'False
      Width           =   9495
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
         Left            =   960
         TabIndex        =   40
         Text            =   "0"
         Top             =   2040
         Width           =   495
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   2280
         TabIndex        =   39
         Text            =   "0.00"
         Top             =   2040
         Width           =   1185
      End
      Begin VB.TextBox FloatText4 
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
         Left            =   1680
         TabIndex        =   5
         Text            =   "0.00"
         Top             =   2640
         Width           =   1665
      End
      Begin VB.TextBox FloatText2 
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
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   7
         TabStop         =   0   'False
         Text            =   "0.00"
         Top             =   3000
         Width           =   1650
      End
      Begin VB.CommandButton Command3D5 
         Appearance      =   0  'Flat
         Caption         =   "&OK"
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
         Left            =   7800
         TabIndex        =   6
         Top             =   2760
         Width           =   1095
      End
      Begin MSDBGrid.DBGrid DBGrid1 
         Height          =   1815
         Left            =   4320
         OleObjectBlob   =   "cob.frx":14E4
         TabIndex        =   36
         TabStop         =   0   'False
         Top             =   480
         Width           =   4965
      End
      Begin VB.Label Label9 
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
         TabIndex        =   42
         Top             =   2040
         Width           =   105
      End
      Begin VB.Label Label8 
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
         Left            =   1680
         TabIndex        =   41
         Top             =   2040
         Width           =   525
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
         TabIndex        =   38
         Top             =   240
         Width           =   4005
      End
      Begin VB.Label Label29 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "COMPROBANTES PENDIENTES"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   4320
         TabIndex        =   37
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
         Left            =   480
         TabIndex        =   20
         Top             =   3000
         Width           =   1020
      End
      Begin VB.Label Label25 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "A Cta. Cobrado"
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
         TabIndex        =   19
         Top             =   2640
         Width           =   1095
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
      Left            =   4800
      Sorted          =   -1  'True
      TabIndex        =   2
      Text            =   "Combo12"
      Top             =   120
      Width           =   3375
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
      Height          =   375
      Left            =   8400
      TabIndex        =   3
      Top             =   120
      Width           =   1095
   End
   Begin VB.TextBox IntText1 
      ForeColor       =   &H000000FF&
      Height          =   285
      Left            =   1200
      TabIndex        =   0
      Text            =   "0"
      Top             =   120
      Width           =   960
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   2880
      TabIndex        =   1
      ToolTipText     =   "Rango de fechas a mostrar"
      Top             =   120
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   529
      _Version        =   327680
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
      Left            =   4200
      TabIndex        =   13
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
      Left            =   2280
      TabIndex        =   12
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
      Left            =   240
      TabIndex        =   11
      Top             =   150
      Width           =   900
   End
End
Attribute VB_Name = "Cob"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Cart As Recordset
Dim Clte As Recordset
Dim CtaCte As Recordset
Dim ContM As Recordset
Dim ContD As Recordset
Dim ContVD As Recordset
Dim Fact As Recordset
Dim Mov As Recordset
Dim ItMov As Recordset
Dim qMov As QueryDef
Dim Qry As QueryDef
Dim Snp As Recordset
Dim QryVal As QueryDef
Dim SnpVal As Recordset

Dim Fila As Long
Dim puede1 As String
Dim puede2 As String
Dim borra1 As String
Dim borra2 As String
Dim Alta As Boolean
Dim ContAC As Long
Dim Antes As Double

Private Sub Borro()
    If borra1 = "SI" Then
        'Borro AC
        DB.Execute "Delete * from [CTA CTE] where [NRO-DEUDA] = " & Mov("Nro-a-Cta") & " and DOC = 'AC'"
    End If
    If borra2 = "SI" Then
        'Borro NC
        DB.Execute "Delete * from [CTA CTE] where [NRO-DEUDA] = " & Mov("Nro-NC") & " and DOC = 'NC'"
    End If
    DB.Execute "Delete * from MOVIMIENTOS where TIPO = 'COBR' and NUMERO = " & IntText1
    '-------------------------------------
    'Actualizo CTA CTE de cada comprobante
    CtaCte.Index = "Deuda+Doc"
    For k = 0 To mFils1 - 1
        If Val(Matriz1(5, k)) <> 0 Then
            Nro = Matriz1(1, k)
            Doc = Matriz1(0, k)
            'Busco Comprobante
            CtaCte.Seek "=", Nro, Doc
            If Not CtaCte.NoMatch Then
                'Actualizo saldo
                CtaCte.Edit
                Sdo = CtaCte("Saldo")
                Sdo = Sdo + Val(Matriz1(5, k))
                CtaCte("Saldo") = Sdo
                CtaCte.Update
            End If
        End If
    Next k
    '-----------------
    'Borro Recibos
    DB.Execute "Delete from [CTA CTE] where DOC = 'RE' and [NRO-PAGO] = " & IntText1
    '-----------------
    'Borro Movimientos
    DB.Execute "Delete * from [MOVIMIENTOS ITEMS] where TIPO = 'COBR' and NUMERO = " & IntText1
End Sub


Private Sub GraboMov()
    'Grabo Movimiento
    Mov.AddNew
    Mov("Tipo") = "COBR"
    Mov("Numero") = IntText1
    Mov("Fecha") = DateText1
    Mov("Cliente") = Combo12.Tag
    Mov("Detalle") = Trim(Text1)
    Mov("Recibo") = Trim(Text3)
    Mov("Neto") = Val(FloatText2)
    If Val(FloatText4) > 0 Then
        'Grabo el # Deuda del reg. A Cta. y el importe
        Mov("Nro-a-Cta") = ContAC
        Mov("Importe-a-Cta") = Val(FloatText4)
    End If
    Mov.Update
    '----------------------------
    If Val(FloatText4) > 0 Then
        ItMov.AddNew
        ItMov("Tipo") = "COBR"
        ItMov("Numero") = IntText1
        ItMov("Cartera") = 4    'AC
        Cl = ""
        Cart.Seek "=", 4    'AC
        If Not Cart.NoMatch Then Cl = Cart("Clase")
        ItMov("Clase") = Cl
        ItMov("Fecha") = DateText1
        ItMov("Creditos") = Val(FloatText4)
        ItMov("Importe") = Val(FloatText4) * (-1)
        ItMov.Update
    End If
    '----------------------------
    For i = 0 To mFils1 - 1
        If Val(Matriz1(5, i)) <> 0 Then
            ItMov.AddNew
            ItMov("Tipo") = "COBR"
            ItMov("Numero") = IntText1
            ItMov("Nro-Int") = Matriz1(1, i)
            If Matriz1(2, i) <> "" Then ItMov("Comprobante") = Matriz1(2, i)
            ItMov("Fecha") = Matriz1(3, i)
            ItMov("Creditos") = Matriz1(5, i)
            ItMov("Importe") = Matriz1(5, i) * (-1)
            'If Cl = "V" Or Cl = "D" Then ItMov("Saldo") = Matriz1(5, i)    ?????????
            ItMov.Update
        End If
    Next i
    '------------------------------------------------------------
    'Contador cheques
    UltVD = 0
    ContVD.MoveFirst
    UltVD = ContVD("Ultimo")
    
    For i = 0 To mFils2 - 1
        ItMov.AddNew
        ItMov("Tipo") = "COBR"
        ItMov("Numero") = IntText1
        ItMov("Cartera") = Matriz2(1, i)
        Cart.Seek "=", Matriz2(1, i)
        If Not Cart.NoMatch Then
            Cl = Cart("Clase")
            ItMov("Clase") = Cl
        End If
        If Cl = "V" Or Cl = "D" Then
            UltVD = UltVD + 1
            ItMov("Nro-Int") = UltVD
        End If
        ItMov("Comprobante") = Matriz2(2, i)
        ItMov("Det-Banco") = Matriz2(3, i)
        ItMov("Fecha") = DateText1
        ItMov("Fecha-Vto") = Matriz2(4, i)
        ItMov("Debitos") = Matriz2(5, i)
        ItMov("Importe") = Matriz2(5, i)
        If Cl = "V" Or Cl = "D" Then ItMov("Saldo") = Matriz2(5, i)
        ItMov.Update
    Next i
    ContVD.Edit
    ContVD("Ultimo") = UltVD
    ContVD.Update
End Sub

Private Sub MeFijo()
    If Val(FloatText1) < Val(FloatText2) Then
        Command3D1.Enabled = False
        Command2.Enabled = True
        Command2.SetFocus
    Else
        Command2.Enabled = False
        Command3D1.Enabled = True
        Command3D1.SetFocus
    End If
End Sub

Private Sub Renumero()
    For i = 0 To mFils2 - 1
        Matriz2(6, mFils2 - 1) = mFils2 - 1
    Next i
End Sub

Private Sub ValidoItem()
    Call Valido(Me, Cart, "Descripcion", Combo1.Text, "Codigo", Combo1)
    If EncontroVal = 1 Then
        Combo1.Text = ""
        Combo1.Tag = ""
        Combo1.SetFocus
        Exit Sub
    End If
    If DateText2 <> "__/__/____" Then
        If Not IsDate(DateText2) Then
            EncontroVal = 1
            DateText2.SetFocus
            Exit Sub
        End If
    End If
    If IsNumeric(Text2) Then
        If Val(Text2) <= 0 Then
            EncontroVal = 1
            Text2.SetFocus
            Exit Sub
        End If
    Else
        EncontroVal = 1
        Text2.SetFocus
        Exit Sub
    End If
End Sub

Private Sub AgrBut_Click()

End Sub

Private Sub BorBut_Click()

End Sub

Private Sub Combo1_GotFocus()
    Call Foco(Combo1)
End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Fil = "Clase <> 'XC' and Clase <> 'XP'"
        Call BCombo(Me, Combo1, "Carteras", "Descripcion", "Codigo", 2, Format$(Fil), Cart)
        If Combo1.Tag <> "" Then
            Text2 = Format(Val(FloatText2) - Val(FloatText1), "Fixed")
            IntText2.SetFocus
        End If
    End If
End Sub


Private Sub Combo12_GotFocus()
    Call Foco(Combo12)
End Sub

Private Sub Combo12_KeyPress(KeyAscii As Integer)
    If Alta Then
        If KeyAscii = 13 Then
            Call BCombo(Me, Combo12, "Clientes", "Razon-Social", "Codigo", 2, "", Clte)
            If Combo12.Tag <> "" Then
                Call TraigoPdtes
                mFils2 = -1
                Erase Matriz2
                DBGrid2.Refresh
                If DBGrid1.Enabled = True Then
                    DBGrid1.SetFocus
                    DBGrid1.Col = 5
                End If
            End If
        End If
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub Command2_Click()
    Panel1.Visible = True
    Call ApagoBotones
    Combo1.SetFocus
End Sub

Private Sub Command3_Click()
    If DBGrid2.Row >= 0 Then
        res = MsgBox("¿Confirma el borrado del ítem " & DBGrid2.Columns(0).Value & " ?", 36)
        If res = 6 Then
            FloatText1 = Format(Val(FloatText1) - Val(DBGrid2.Columns(5).Value), "Fixed")
            Call BorroFilaM(DBGrid2, ByVal Fila, Matriz2, mFils2, mCols2)
            Call Renumero
            DBGrid2.Refresh
        End If
        Command3.Enabled = False
        Call MeFijo
    End If
End Sub


Private Sub Command3D1_Click()
'    On Error GoTo ErrorHandler
    'DB.BeginTrans
    If Alta = True Then     'Registrar Pago
        EncontroVal = 0
        Call ValidoDatos
        If EncontroVal = 0 Then
            Call Grabo
            If Val(FloatText4) > 0 Then Call GraboAC
            Call GraboMov
            MsgBox "COBRANZA Nº : " & Trim(IntText1), 64, "GRABACION OK"
'            r = MsgBox("¿ Desea imprimir un Recibo ?", 36)
'            If r = 6 Then Call Imprimo
            Call Command3D2_Click
        End If
    Else    'Borrar Pago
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
                    CtaCte.Seek "=", Mov("Nro-A-Cta"), "AC"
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
                    Call Borro
                    MsgBox "El pago ha sido borrado", 64, "ELIMINACION OK"
                    Call Command3D2_Click
                End If
            End If
        End If
    End If
    'DB.CommitTrans
    Exit Sub

ErrorHandler:
    MsgBox "Operación Anulada", 16
    DB.Rollback
    Call Command3D2_Click
    Exit Sub
End Sub

Private Sub Command3D2_Click()
    Call Limpio
    IntText1.SetFocus
End Sub

Private Sub Command3D5_Click()
    OK = "N"
    If Val(FloatText4) > 0 Or Val(FloatText2) > 0 Then
        OK = "S"
    Else
        For v = 0 To mFils1 - 1
            If Val(Matriz1(5, v)) <> 0 Then
                OK = "S"
                Exit For
            End If
        Next v
    End If
    If OK = "S" Then
        Frame3D2.Visible = True
        DBGrid1.Enabled = False
        DBGrid2.Enabled = True
        Command2.Enabled = True
        Command2.SetFocus
    End If
End Sub

Private Sub Command5_Click()
    Combo1.Text = ""
    Combo1.Tag = ""
    IntText2.Text = 0
    Text4.Text = ""
    Call BorroFechaL(DateText2)
    Text2.Text = 0
    Panel1.Visible = False
    Call PrendoBotones
    Call MeFijo
End Sub

Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If Alta Then
        If KeyAscii = 13 Then
            If Not IsDate(DateText1) Then
                Call BorroFecha(DateText1)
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
        If DateText2 <> "" Then
            If Not IsDate(DateText2) Then
                Call BorroFechaL(DateText2)
            Else
                Text2.SetFocus
            End If
        Else
            Text2.SetFocus
        End If
    End If
End Sub


Private Sub DBGrid1_AfterColUpdate(ByVal ColIndex As Integer)
    If ColIndex = 5 Then
        FloatText2 = Format(Val(FloatText2) + Val(DBGrid1.Columns(5).Value), "Fixed")
        If DBGrid1.Columns(6).Value = mFils1 - 1 Then
            SendKeys "{UP}", True
        Else
            SendKeys "{DOWN}", True
        End If
        'Parche trucho para que actualice matriz
        F = DBGrid1.Columns(6).Value
        If F = 0 Then
            Matriz1(5, 0) = DBGrid1.Columns(5).Value
        End If
    End If
End Sub


Private Sub DBGrid1_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
    If ColIndex = 5 Then
        DBGrid1.Columns(5).Value = Format(DBGrid1.Columns(5).Value, "Fixed")
        If Not IsNumeric(DBGrid1.Columns(5).Value) Then
            Cancel = True
            MsgBox "Debe ingresar un valor numérico", vbCritical
            Exit Sub
        End If
        If Val(DBGrid1.Columns(5).Value) > Val(DBGrid1.Columns(4).Value) Then
            Cancel = True
            MsgBox "No puede ingresar un valor mayor al Saldo", vbCritical
        Else
            FloatText2 = Format(Val(FloatText2) - OldValue, "Fixed")
        End If
    End If
End Sub

Private Sub DBGrid1_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    Call LeoDatosM(ByVal RowBuf, StartLocation, ByVal ReadPriorRows, Matriz1, ByVal mFils1)
End Sub


Private Sub DBGrid1_UnboundWriteData(ByVal RowBuf As MSDBGrid.RowBuffer, WriteLocation As Variant)
    Call EscriboDatosM(ByVal RowBuf, WriteLocation, Matriz1, ByVal mCols1)
End Sub


Private Sub DBGrid2_DblClick()
    If DBGrid2.Row >= 0 Then
        Fila = DBGrid2.Columns(6).Value
        Command3.Enabled = True
        Command3.SetFocus
    End If
End Sub

Private Sub DBGrid2_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    Call LeoDatosM(ByVal RowBuf, StartLocation, ByVal ReadPriorRows, Matriz2, ByVal mFils2)
End Sub


Private Sub FloatText4_GotFocus()
    Antes = Val(FloatText4)
End Sub

Private Sub FloatText4_KeyPress(KeyAscii As Integer)
    If Alta Then
        If KeyAscii = 13 Then
            If IsNumeric(FloatText4) Then
                FloatText4 = Format(FloatText4, "Fixed")
                'Resto por si ya había ingresado
                FloatText2 = Format(Val(FloatText2) - Antes + Val(FloatText4), "Fixed")
                Command3D5.SetFocus
            Else
                FloatText4 = 0
            End If
        End If
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub Form_Activate()
    If Frame3D2.Visible Then
        Text3.SetFocus
    Else
        If Frame3D1.Visible Then
            If Command3D5.Enabled = True Then
                Command3D5.SetFocus
            Else
                Command3D2.SetFocus
            End If
        Else
            IntText1.SetFocus
        End If
    End If
End Sub

Private Sub AgregoItem()
    Call PrendoBotones
    If mFils2 < 0 Then mFils2 = 0
    mFils2 = mFils2 + 1
    ReDim Preserve Matriz2(mCols2, mFils2)
    '--------------------
    Matriz2(0, mFils2 - 1) = Combo1.Text
    Matriz2(1, mFils2 - 1) = Combo1.Tag
    Matriz2(2, mFils2 - 1) = IntText2
    Matriz2(3, mFils2 - 1) = Text4
    If IsDate(DateText2) Then Matriz2(4, mFils2 - 1) = DateText2
    Matriz2(5, mFils2 - 1) = Format(Val(Text2), "Fixed")
    Matriz2(6, mFils2 - 1) = mFils2 - 1
    FloatText1 = Format(Val(FloatText1) + Val(Text2), "Fixed")
    '--------------------
    DBGrid2.Refresh
    DBGrid2.Enabled = True
    Panel1.Visible = False
End Sub


Private Sub ApagoBotones()
    Command2.Enabled = False
    Command3.Enabled = False
End Sub



Private Sub PrendoBotones()
    Command2.Enabled = True
    Command3.Enabled = True
End Sub




Private Sub Form_Load()
    Call CentraForm(Me)
    Set Clte = DB.OpenRecordset("Clientes")
    Set Cart = DB.OpenRecordset("Carteras")
    Set CtaCte = DB.OpenRecordset("Cta Cte")
    Set Fact = DB.OpenRecordset("Facturas")
    Set Mov = DB.OpenRecordset("Movimientos")
    Set ItMov = DB.OpenRecordset("Movimientos Items")
    Set ContM = DB.OpenRecordset("Contador Mov")
    Set ContD = DB.OpenRecordset("Contador Facturas")
    Set ContVD = DB.OpenRecordset("Contador VD")
    Call Limpio
'    Call Lleno(Cart, Combo1, "Descripcion")
    Fil = "Clase <> 'XC' and Clase <> 'XP'"
    Call LlenoF("Carteras", Combo1, "Descripcion", Format$(Fil))
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Erase Matriz1
    Erase Matriz2
End Sub

Private Sub LlenoGrid1()
    mFils1 = -1
    mCols1 = 6
    Erase Matriz1
    Set Snp = Nothing
    xCons = "Comprobantes Pdtes"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Clte = Combo12.Tag
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils1 = Snp.RecordCount
        ReDim Matriz1(mCols1, mFils1)
        For F = 0 To mFils1 - 1
            Matriz1(0, F) = Snp("Doc")
            Matriz1(1, F) = Snp("Nro-Deuda")
            Matriz1(2, F) = Format(Snp("Nro-Fac"), "00000000")
            Matriz1(3, F) = Snp("Fecha")
            Matriz1(4, F) = Format(Snp("Saldo"), "Fixed")
            Matriz1(5, F) = 0
            Matriz1(6, F) = F
            If F <> mFils1 - 1 Then Snp.MoveNext
        Next F
    End If
    DBGrid1.Refresh
End Sub

Private Sub LlenoGrid1Bis()
    mFils1 = -1
    mCols1 = 6
    Erase Matriz1
    Set Snp = Nothing
    xCons = "Comprobantes Cancelados"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Pago = IntText1
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils1 = Snp.RecordCount
        ReDim Matriz1(mCols1, mFils1)
        For F = 0 To mFils1 - 1
            Matriz1(0, F) = Snp("Doc")
            Matriz1(1, F) = Snp("Registros del Pago.Nro-Deuda")
            Matriz1(2, F) = Format(Snp("Nro-Fac"), "00000000")
            Matriz1(3, F) = Snp("Fecha")
            Matriz1(4, F) = Format(Snp("Importe"), "Fixed")
            Matriz1(5, F) = Snp("Cancelado")
            Matriz1(6, F) = F
            If F <> mFils1 - 1 Then Snp.MoveNext
        Next F
    End If
    DBGrid1.Refresh
End Sub

Private Sub LlenoGrid2()
    mFils2 = -1
    mCols2 = 6
    Erase Matriz2
    Set SnpVal = Nothing
    xCons = "Valores del Pago"
    Set QryVal = DB.QueryDefs(xCons)
    QryVal!Pago = IntText1.Text
    Set SnpVal = QryVal.OpenRecordset(dbOpenSnapshot)
    If SnpVal.RecordCount > 0 Then
        SnpVal.MoveLast: SnpVal.MoveFirst
        mFils2 = SnpVal.RecordCount
        ReDim Matriz2(mCols2, mFils2)
        For F = 0 To mFils2 - 1
            Matriz2(0, F) = SnpVal("Carteras.Descripcion")
            Matriz2(1, F) = SnpVal("Cartera")
            Matriz2(2, F) = SnpVal("Comprobante")
            Matriz2(3, F) = SnpVal("Det-Banco")
            Matriz2(4, F) = SnpVal("Fecha-Vto")
            Matriz2(5, F) = Format(SnpVal("Debitos"), "Fixed")
            Matriz2(6, F) = F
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
    '------------------------------------------------
    'Grabo CC
    'Actualizo CTA CTE de cada comprobante
    CtaCte.Index = "Deuda+Doc"
    For k = 0 To mFils1 - 1
        If Val(Matriz1(5, k)) <> 0 Then
            Deu = Trim(Matriz1(1, k))
            Docu = Trim(Matriz1(0, k))
            CtaCte.Seek "=", Deu, Docu
            If Not CtaCte.NoMatch Then
                'Actualizo saldo
                CtaCte.Edit
                Sdo = CtaCte("Saldo")
                Sdo = Sdo - Val(Matriz1(5, k))
                CtaCte("Saldo") = Sdo
                CtaCte.Update
                'Registro pago
                CtaCte.AddNew
                CtaCte("Nro-Deuda") = Matriz1(1, k)
                CtaCte("Cliente") = Combo12.Tag
                CtaCte("Nro-Pago") = IntText1
                CtaCte("Referencia") = Trim(Text3)      '# Recibo
                CtaCte("Fecha") = DateText1
                CtaCte("Creditos") = 0
                CtaCte("Importe") = Val(Matriz1(5, k)) * (-1)
                CtaCte("Saldo") = 0
                CtaCte("Doc") = "RE"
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
    CtaCte("Creditos") = Val(FloatText2) - Val(FloatText4)
    CtaCte("Importe") = 0
    CtaCte("Saldo") = 0
    CtaCte("Doc") = "RE"
    CtaCte.Update
End Sub

Private Sub GraboAC()
    'Miro último nro. de deuda
    ContD.MoveFirst
    ContD.Edit
    ContAC = ContD("Ultimo")
    ContD("Ultimo") = ContAC + 1
    ContD.Update
    ContAC = ContD("Ultimo")
    
    'Grabo registro A Cuenta
    CtaCte.AddNew
    CtaCte("Nro-Deuda") = ContAC
    CtaCte("Cliente") = Combo12.Tag
    CtaCte("Fecha") = DateText1
    CtaCte("Creditos") = Val(FloatText4)
    CtaCte("Importe") = Val(FloatText4) * (-1)
    CtaCte("Saldo") = Val(FloatText4) * (-1)
    CtaCte("Doc") = "AC"
    CtaCte.Update
End Sub

Private Sub IntText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IntText1 = "" Then IntText1 = 0
        If Not IsNumeric(IntText1) Then
            IntText1 = 0
            Exit Sub
        End If
        Mov.Index = "Tipo+Nro"
        Mov.Seek "=", "COBR", IntText1
        If Mov.NoMatch Then     'Alta
            Alta = True
            Label24.Caption = "COMPROBANTES PENDIENTES"
            Command3D1.Caption = "&Registrar Pago"
            Command3D5.Enabled = True
            IntText1.Locked = True
            DateText1 = Date
            DateText1.SetFocus
        Else        'Consulta / Modificación
            Alta = False
            IntText1.Locked = True
            Label24.Caption = "COMPROBANTES CANCELADOS"
            Command3D1.Caption = "&Borrar Pago"
            Call TraigoDatos
            Call ApagoBotones
            Command3D2.SetFocus
        End If
    End If
End Sub

Private Sub Limpio()
    mFils1 = -1
    mCols1 = 6
    Erase Matriz1
    DBGrid1.Enabled = False
    DBGrid1.Refresh
    mFils2 = -1
    mCols2 = 6
    Erase Matriz2
    DBGrid2.Enabled = False
    DBGrid2.Refresh
    Text1 = ""
    Text3 = ""
    Combo12.Clear: Combo12.Text = "": Combo12.Tag = ""
    Call BorroFechaL(DateText1)
    IntText1 = 0: IntText1.Locked = False
    IntText7 = 0
    FloatText1 = 0
    FloatText2 = 0
    FloatText4 = 0
    Frame3D1.Visible = False
    Frame3D2.Visible = False
    Command3D1.Enabled = False
    Alta = False
    '-----------
    Combo1.Text = ""
    Combo1.Tag = ""
    IntText2.Text = 0
    Text4.Text = ""
    Call BorroFechaL(DateText2)
    Text2.Text = 0
    Panel1.Visible = False
End Sub

Private Sub IntText2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        Text4.SetFocus
    End If
End Sub


Private Sub Text1_KeyPress(KeyAscii As Integer)
    If Alta Then
        If KeyAscii = 13 Then
            Text1 = UCase$(Text1)
            If Command3D1.Enabled = True Then Command3D1.SetFocus
        End If
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Not IsNumeric(Text2) Then
            Text2 = 0
            Exit Sub
        End If
        Text2 = Format(Text2, "Fixed")
        If (Val(Text2) <> 0) Or (Val(Text2) = 0 And Val(FloatText2) = 0) Then
            If Val(Text2) <= Val(FloatText2) - Val(FloatText1) Then
                EncontroVal = 0
                Call ValidoItem
                If EncontroVal = 0 Then
                    Call AgregoItem
                    Combo1.Text = ""
                    Combo1.Tag = ""
                    IntText2 = 0
                    Text4 = ""
                    Call BorroFechaL(DateText2)
                    Text2 = 0
                    Call MeFijo
                End If
            Else
                Text2 = Val(FloatText2) - Val(FloatText1)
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

Private Sub TraigoDatos()
    If Mov("Fecha") <> "" Then DateText1 = Mov("Fecha")
    Call Traigo(Me, Clte, "Codigo", Mov("Cliente"), "Razon-Social", Combo12)
    If Mov("Cliente") <> "" Then Combo12.Tag = Mov("Cliente")
    If Mov("Planilla") <> "" Then IntText7 = Mov("Planilla")
    If Mov("Recibo") <> "" Then Text3 = Mov("Recibo")
    If Mov("Detalle") <> "" Then Text1 = Mov("Detalle")
    If Mov("Neto") <> "" Then
        FloatText2 = Mov("Neto")
        FloatText1 = Mov("Neto")
    End If
    If Mov("Importe-a-Cta") <> "" Then FloatText4 = Mov("Importe-a-Cta")
    If Mov("Cuenta-a-Cta") <> "" Then Combo3.Tag = Mov("Cuenta-a-Cta")
    
    Frame3D1.Visible = True
    DBGrid1.Columns(4).Caption = "Importe"
    Command3D1.Enabled = True
    Command3D5.Enabled = False
    Call LlenoGrid1Bis
    Call LlenoGrid2
    Frame3D2.Visible = True
End Sub

Private Sub TraigoPdtes()
    DBGrid1.Columns(4).Caption = "Saldo"
    Call LlenoGrid1
    If mFils1 > 0 Then
        DBGrid1.Enabled = True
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
    Call Valido(Me, Clte, "Razon-Social", Combo12.Text, "Codigo", Combo12)
    If EncontroVal = 1 Then
        Combo12.Text = ""
        Combo12.SetFocus
        Exit Sub
    End If
    'Me fijo si ingresó algo
    'LO SACO PORQUE NO ANDA SI HAY 1 SOLA FILA!!!!!!!!!
 '   If Val(FloatText4) = 0 Then
 '       EncontroVal = 1
 '       For v = 0 To mFils1 - 1
 '           If Val(Matriz1(5, v)) <> 0 Then
 '               EncontroVal = 0
 '               Exit For
 '           End If
 '       Next v
  '      If EncontroVal = 1 Then MsgBox "No se ha ingresado importe", vbCritical
  '  End If
End Sub

Private Sub Text4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        Text4 = UCase$(Text4)
        DateText2.SetFocus
    End If

End Sub


