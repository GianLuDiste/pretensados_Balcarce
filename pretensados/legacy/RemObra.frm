VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "comctl32.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form RemObra 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Remitos por Obra"
   ClientHeight    =   7035
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9345
   Icon            =   "RemObra.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7035
   ScaleWidth      =   9345
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   5240
      Index           =   1
      Left            =   360
      TabIndex        =   30
      Top             =   600
      Width           =   8655
      Begin VB.CommandButton Command3 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   3720
         Picture         =   "RemObra.frx":23D2
         Style           =   1  'Graphical
         TabIndex        =   54
         ToolTipText     =   "Eliminar ítem"
         Top             =   3000
         Width           =   735
      End
      Begin VB.CommandButton Command7 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   2880
         Picture         =   "RemObra.frx":295C
         Style           =   1  'Graphical
         TabIndex        =   53
         ToolTipText     =   "Modificar ítem"
         Top             =   3000
         Width           =   735
      End
      Begin VB.CommandButton Command9 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   1680
         Picture         =   "RemObra.frx":2EE6
         Style           =   1  'Graphical
         TabIndex        =   52
         ToolTipText     =   "Agregar H° elaborado"
         Top             =   3000
         Width           =   735
      End
      Begin VB.CommandButton Command1 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   960
         Picture         =   "RemObra.frx":3470
         Style           =   1  'Graphical
         TabIndex        =   51
         ToolTipText     =   "Agregar materia prima"
         Top             =   3000
         Width           =   735
      End
      Begin VB.CommandButton Command2 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   240
         Picture         =   "RemObra.frx":39FA
         Style           =   1  'Graphical
         TabIndex        =   50
         ToolTipText     =   "Agregar artículo"
         Top             =   3000
         Width           =   735
      End
      Begin VB.TextBox Text13 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   4920
         TabIndex        =   10
         Text            =   "0"
         Top             =   3120
         Width           =   495
      End
      Begin MSDBGrid.DBGrid DBGrid1 
         Height          =   2775
         Left            =   120
         OleObjectBlob   =   "RemObra.frx":3F84
         TabIndex        =   9
         Top             =   120
         Width           =   8415
      End
      Begin VB.Frame Frame2 
         Height          =   1335
         Left            =   120
         TabIndex        =   33
         Top             =   3840
         Width           =   8415
         Begin VB.CommandButton Command6 
            Appearance      =   0  'Flat
            Caption         =   "Cancelar"
            Height          =   735
            Left            =   7440
            Picture         =   "RemObra.frx":54AE
            Style           =   1  'Graphical
            TabIndex        =   49
            ToolTipText     =   "Cancelar"
            Top             =   360
            Width           =   735
         End
         Begin VB.ComboBox Combo5 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   720
            Sorted          =   -1  'True
            TabIndex        =   15
            Text            =   "Combo5"
            Top             =   960
            Width           =   4695
         End
         Begin VB.TextBox Text2 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   4680
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   14
            Text            =   "Text2"
            Top             =   600
            Width           =   705
         End
         Begin VB.ComboBox Combo4 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   720
            Sorted          =   -1  'True
            TabIndex        =   13
            Text            =   "Combo4"
            Top             =   600
            Width           =   3975
         End
         Begin VB.ComboBox Combo3 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   720
            Sorted          =   -1  'True
            TabIndex        =   12
            Text            =   "Combo3"
            Top             =   240
            Width           =   4695
         End
         Begin VB.TextBox Text9 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   6240
            MaxLength       =   50
            TabIndex        =   17
            Text            =   "0"
            Top             =   600
            Width           =   1065
         End
         Begin VB.TextBox Text7 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   5520
            MaxLength       =   50
            TabIndex        =   16
            Text            =   "0"
            Top             =   600
            Width           =   705
         End
         Begin VB.Label Label7 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Hº Elab."
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   120
            TabIndex        =   44
            Top             =   960
            Width           =   585
         End
         Begin VB.Label Label5 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Material"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   120
            TabIndex        =   43
            Top             =   600
            Width           =   555
         End
         Begin VB.Label Label13 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Artículo"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   120
            TabIndex        =   36
            Top             =   240
            Width           =   555
         End
         Begin VB.Label Label15 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Cant. Ent."
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   5520
            TabIndex        =   35
            ToolTipText     =   "Cantidad entregada"
            Top             =   360
            Width           =   705
         End
         Begin VB.Label Label16 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Precio Unitario"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   6240
            TabIndex        =   34
            Top             =   360
            Width           =   1035
         End
      End
      Begin VB.TextBox Text8 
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
         ForeColor       =   &H00004000&
         Height          =   285
         Left            =   6840
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   11
         Text            =   "0.00"
         Top             =   3120
         Width           =   1425
      End
      Begin VB.Label Label17 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "xxxxxxxxxx"
         ForeColor       =   &H000000C0&
         Height          =   195
         Left            =   120
         TabIndex        =   31
         Top             =   3600
         Width           =   720
      End
      Begin VB.Label Label22 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "#"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   4680
         TabIndex        =   42
         Top             =   3120
         Width           =   105
      End
      Begin VB.Label Label18 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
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
         ForeColor       =   &H00004000&
         Height          =   285
         Left            =   5760
         TabIndex        =   32
         Top             =   3120
         Width           =   975
      End
   End
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   5175
      Index           =   0
      Left            =   600
      TabIndex        =   19
      Top             =   600
      Width           =   8055
      Begin VB.CheckBox Check1 
         Caption         =   "No facturar"
         ForeColor       =   &H00800000&
         Height          =   255
         Left            =   6360
         TabIndex        =   41
         Top             =   720
         Width           =   1215
      End
      Begin VB.TextBox Text12 
         Height          =   285
         Left            =   5400
         MaxLength       =   50
         TabIndex        =   8
         Text            =   "Text12"
         ToolTipText     =   "Nro. de patente del transporte"
         Top             =   3840
         Width           =   1575
      End
      Begin VB.TextBox Text11 
         Height          =   285
         Left            =   1920
         MaxLength       =   50
         TabIndex        =   7
         Text            =   "Text11"
         Top             =   3840
         Width           =   2295
      End
      Begin VB.ComboBox Combo2 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1920
         Sorted          =   -1  'True
         TabIndex        =   6
         Text            =   "Combo2"
         Top             =   3360
         Width           =   5055
      End
      Begin VB.TextBox Text10 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   6000
         MaxLength       =   50
         TabIndex        =   5
         Text            =   "0"
         ToolTipText     =   "Nro. impreso del remito"
         Top             =   2880
         Width           =   975
      End
      Begin VB.Frame Frame3 
         Caption         =   "  Datos de la Obra  "
         Height          =   1335
         Left            =   240
         TabIndex        =   27
         Top             =   1200
         Width           =   7335
         Begin VB.ComboBox Combo1 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   240
            Sorted          =   -1  'True
            TabIndex        =   1
            Text            =   "Combo1"
            Top             =   600
            Width           =   5775
         End
         Begin MSMask.MaskEdBox DateText2 
            Height          =   300
            Left            =   6120
            TabIndex        =   2
            ToolTipText     =   "Fecha del remito"
            Top             =   600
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
         Begin VB.Label Label8 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Descripción"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   240
            TabIndex        =   29
            Top             =   360
            Width           =   840
         End
         Begin VB.Label Label6 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Fecha inicio"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   6120
            TabIndex        =   28
            Top             =   360
            Width           =   855
         End
      End
      Begin VB.TextBox Text1 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1920
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   3
         Text            =   "0"
         ToolTipText     =   "Nro. impreso del remito"
         Top             =   2880
         Width           =   975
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
         Left            =   1320
         TabIndex        =   0
         Text            =   "0"
         ToolTipText     =   "Número Interno"
         Top             =   720
         Width           =   1215
      End
      Begin MSMask.MaskEdBox DateText1 
         Height          =   300
         Left            =   3840
         TabIndex        =   4
         ToolTipText     =   "Fecha del remito"
         Top             =   2880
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
      Begin VB.Label Label20 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nº Patente"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   4440
         TabIndex        =   40
         Top             =   3840
         Width           =   780
      End
      Begin VB.Label Label19 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Chofer"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   840
         TabIndex        =   39
         Top             =   3840
         Width           =   465
      End
      Begin VB.Label Label3 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Transportista"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   840
         TabIndex        =   38
         Top             =   3360
         Width           =   915
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Bultos"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   5400
         TabIndex        =   26
         Top             =   2880
         Width           =   435
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   3240
         TabIndex        =   25
         Top             =   2880
         Width           =   450
      End
      Begin VB.Label Label21 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nro. Impreso"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   840
         TabIndex        =   24
         Top             =   2880
         Width           =   900
      End
      Begin VB.Label Label14 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "< 0 = Nuevo >"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2640
         TabIndex        =   22
         Top             =   750
         Width           =   1020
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
         Left            =   480
         TabIndex        =   21
         Top             =   720
         Width           =   780
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "- NUEVO REMITO -"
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
         Left            =   3960
         TabIndex        =   20
         Top             =   720
         Visible         =   0   'False
         Width           =   1920
      End
   End
   Begin VB.Frame Frame4 
      Height          =   855
      Left            =   240
      TabIndex        =   23
      Top             =   6000
      Width           =   8895
      Begin VB.CommandButton Command3D2 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   1560
         Picture         =   "RemObra.frx":7880
         Style           =   1  'Graphical
         TabIndex        =   48
         ToolTipText     =   "Cancelar las modificaciones"
         Top             =   240
         Width           =   810
      End
      Begin VB.CommandButton Command3D1 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   720
         Picture         =   "RemObra.frx":7B8A
         Style           =   1  'Graphical
         TabIndex        =   47
         ToolTipText     =   "Guardar los cambios"
         Top             =   240
         Width           =   810
      End
      Begin VB.CommandButton Command3D3 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   2400
         Picture         =   "RemObra.frx":7C0B
         Style           =   1  'Graphical
         TabIndex        =   46
         ToolTipText     =   "Borrar"
         Top             =   240
         Width           =   810
      End
      Begin VB.CommandButton Command3D4 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   7320
         Picture         =   "RemObra.frx":8195
         Style           =   1  'Graphical
         TabIndex        =   45
         ToolTipText     =   "Consultar"
         Top             =   240
         Width           =   810
      End
      Begin VB.CommandButton Command4 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   6480
         Picture         =   "RemObra.frx":8B97
         Style           =   1  'Graphical
         TabIndex        =   37
         ToolTipText     =   "Imprimir"
         Top             =   240
         Width           =   810
      End
   End
   Begin ComctlLib.TabStrip TabStrip1 
      Height          =   5655
      Left            =   240
      TabIndex        =   18
      Top             =   240
      Width           =   8895
      _ExtentX        =   15690
      _ExtentY        =   9975
      _Version        =   327682
      BeginProperty Tabs {0713E432-850A-101B-AFC0-4210102A8DA7} 
         NumTabs         =   2
         BeginProperty Tab1 {0713F341-850A-101B-AFC0-4210102A8DA7} 
            Caption         =   "Datos del Remito"
            Key             =   ""
            Object.Tag             =   ""
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {0713F341-850A-101B-AFC0-4210102A8DA7} 
            Caption         =   "Artículos entregados"
            Key             =   ""
            Object.Tag             =   ""
            ImageVarType    =   2
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
End
Attribute VB_Name = "RemObra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim CurFrame As Integer
Dim Fila As Long
Dim Obra As Recordset
Dim Transp As Recordset
Dim Artic As Recordset
Dim Mater As Recordset
Dim Remito As Recordset
Dim ItRem As Recordset
Dim Contador As Recordset
Dim Stock As Recordset
Dim HiStock As Recordset
Dim StoA As Recordset
Dim MovA As Recordset
Dim StoMP As Recordset
Dim MovMP As Recordset
Dim qIns As QueryDef
Dim Permiso As String
Dim op As String * 1
Private Sub AgregarItem()
    ApagarCampos
    PrenderBotones
    
    If op = "A" Then
        If mFils < 0 Then mFils = 0
        mFils = mFils + 1
        ReDim Preserve Matriz(mCols, mFils)
        '--------------------
        If Combo3.Tag <> "" Then
            Matriz(0, mFils - 1) = Combo3.Text
            Matriz(1, mFils - 1) = Combo3.Tag
            Matriz(2, mFils - 1) = 0
            Matriz(8, mFils - 1) = "A"
        End If
        If Combo4.Tag <> "" Then
            Matriz(0, mFils - 1) = Combo4.Text
            Matriz(1, mFils - 1) = 0
            Matriz(2, mFils - 1) = Combo4.Tag
            Matriz(7, mFils - 1) = Text2.Text
            Matriz(8, mFils - 1) = "M"
        End If
        If Combo5.Tag <> "" Then
            Matriz(0, mFils - 1) = Combo5.Text
            Matriz(1, mFils - 1) = Combo5.Tag
            Matriz(2, mFils - 1) = 0
            Matriz(8, mFils - 1) = "H"
        End If
        Matriz(3, mFils - 1) = Text7
        Matriz(4, mFils - 1) = ADecimal(gbSepDec, CDbl(Text9.Text))
        Matriz(5, mFils - 1) = ADecimal(gbSepDec, CDbl(Text7.Text) * CDbl(Text9.Text))
        Matriz(6, mFils - 1) = mFils - 1
        Text8 = ADecimal(gbSepDec, CDbl(Text8.Text) + CDbl(Matriz(5, mFils - 1)))
        '--------------------
    Else
        If Combo3.Tag <> "" Then
            Matriz(0, Fila) = Combo3.Text
            Matriz(1, Fila) = Combo3.Tag
            Matriz(2, Fila) = 0
            Matriz(8, Fila) = "A"
        End If
        If Combo4.Tag <> "" Then
            Matriz(0, Fila) = Combo4.Text
            Matriz(1, Fila) = 0
            Matriz(2, Fila) = Combo4.Tag
            Matriz(7, Fila) = Text2.Text
            Matriz(8, Fila) = "M"
        End If
        If Combo5.Tag <> "" Then
            Matriz(0, Fila) = Combo5.Text
            Matriz(1, Fila) = Combo5.Tag
            Matriz(2, Fila) = 0
            Matriz(8, Fila) = "H"
        End If
        Matriz(3, Fila) = Text7
        Matriz(4, Fila) = ADecimal(gbSepDec, CDbl(Text9.Text))
        Matriz(5, Fila) = ADecimal(gbSepDec, CDbl(Text7.Text) * CDbl(Text9.Text))
        Text8 = ADecimal(gbSepDec, (Text8.Text) + CDbl(Matriz(5, Fila)))
    End If
    DBGrid1.Refresh
    DBGrid1.Enabled = True
    Text13 = ""
End Sub

Private Sub Alta()
    Command3D1.Enabled = True
    Command3D2.Enabled = True
    Command3D3.Enabled = False
    Command3D4.Enabled = False
    Label1.Visible = True
    '-----------------------------------------------------
    Command2.Enabled = True
    Command3.Enabled = True
    '-----------------------------------------------------
    Combo1.SetFocus '<<<
End Sub



Private Sub DatosObra()
    Obra.Index = "IdObra"
    Obra.Seek "=", Combo1.Tag
    If Not Obra.NoMatch Then
        DateText2.Text = Obra("Fecha_Inicio")
    End If
End Sub

Private Sub Grabar()
    If IntText1.Text = 0 Then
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
        
    'Deshabilito el handler porque sino no puedo actualizar stocks ni ítems
    'On Error GoTo ErrorHandler
    'DBengine.BeginTrans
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
        Remito.AddNew
        Remito("IdRemito") = IntText1   '<<<
    Else
        Remito.Index = "IdRemito"    '<<<
        Remito.Seek "=", Trim(IntText1)     '<<<
        Remito.Edit '<<<
    End If
    'Campos <<< --------------------------
    If IsDate(DateText1) Then
        Remito("Fecha") = DateText1
    Else
        Remito("Fecha") = Null
    End If
    Remito("IdObra") = Trim(Combo1.Tag)
    Remito("Imp-Total") = CDbl(Text8)
    Remito("Bultos") = CDbl(Text10)
    If Combo2.Tag <> "" Then
        Remito("Transportista") = Trim(Combo2.Tag)
    Else
        Remito("Transportista") = Null
    End If
    Remito("Chofer") = Text11
    Remito("Patente") = Text12
    Remito("Estado") = "P"
    If Check1.Value = 0 Then
        Remito("No-Facturar") = "F"
    Else
        Remito("No-facturar") = "V"
    End If
    Remito.Update  '<<<
    '---------------------------------------------
    Stock.Index = "Articulo"
    HiStock.Index = "Fecha+Art"
    StoA.Index = "Articulo"
        
    'Ítems
    If Label1.Visible = False Then
        DB.Execute "Delete * from [REMITOS_OBRAS_ITEMS] where [IDREMITO]= " & IntText1
        
        'Repongo stock de artículos ...
        Set rststk = DB.OpenRecordset("SELECT Articulo, Cantidad FROM Stock_Art_Mov where IDREM_OBRA = " & IntText1)
        If rststk.RecordCount > 0 Then
            rststk.MoveFirst
            Do Until rststk.EOF
                Stock.Seek "=", rststk("Articulo")
                If Stock.NoMatch Then
                    Stock.AddNew
                    Stock("Articulo") = rststk("Articulo")
                    Stock("Stock-Ini") = rststk("Cantidad")
                    Stock("Stock-Act") = rststk("Cantidad")
                    Stock.Update
                Else
                    Stock.Edit
                    Stock("Stock-Act") = Stock("Stock-Act") + rststk("Cantidad")
                    Stock.Update
                End If
                        
                StoA.Seek "=", rststk("Articulo")
                If StoA.NoMatch Then
                    StoA.AddNew
                    StoA("Articulo") = rststk("Articulo")
                    StoA("Cantidad") = rststk("Cantidad")
                    StoA("Fecha") = DateText1
                    StoA.Update
                Else
                    StoA.Edit
                    Can = StoA("Cantidad") + rststk("Cantidad")
                    StoA("Cantidad") = Can
                    If DateValue(DateText1) > DateValue(StoA("Fecha")) Then StoA("Fecha") = DateText1
                    StoA.Update
                End If
                rststk.MoveNext
            Loop
        End If
        Set rststk = Nothing
        
        'Repongo stock de materiales ...
        Set rststk = DB.OpenRecordset("SELECT Material, Cantidad FROM Stock_MP_Mov where IDREM_OBRA = " & IntText1)
        If rststk.RecordCount > 0 Then
            rststk.MoveFirst
            Do Until rststk.EOF
                StoMP.Seek "=", rststk("Material")
                If StoMP.NoMatch Then
                    StoMP.AddNew
                    StoMP("Material") = rststk("Material")
                    StoMP("Cantidad") = rststk("Cantidad")
                    StoMP("Fecha") = DateText1
                    StoMP.Update
                Else
                    StoMP.Edit
                    Can = StoMP("Cantidad") + rststk("Cantidad")
                    StoMP("Cantidad") = Can
                    If DateValue(DateText1) > DateValue(StoMP("Fecha")) Then StoMP("Fecha") = DateText1
                    StoMP.Update
                End If
                rststk.MoveNext
            Loop
        End If
        
        '... y luego borro los mov. de stock viejos
        DB.Execute "Delete * from STOCK_ART_MOV where IDREM_OBRA = " & IntText1
        DB.Execute "Delete * from STOCK_MP_MOV where IDREM_OBRA = " & IntText1
        
        Set rststk = Nothing
    End If
    
    For i = 0 To mFils - 1
        If CDbl(Matriz(3, i)) > 0 Then
            ItRem.AddNew
            ItRem("IdRemito") = IntText1
            'If Matriz(1, i) <> 0 Then ItRem("Tipo_Mat") = "A"
            'If Matriz(2, i) <> 0 Then ItRem("Tipo_Mat") = "M"
            ItRem("Tipo_Mat") = Matriz(8, i)
            ItRem("Articulo") = Matriz(1, i)
            ItRem("Material") = Matriz(2, i)
            ItRem("Cantidad") = CDbl(Matriz(3, i))
            ItRem("Imp-Unit") = CDbl(Matriz(4, i))
            ItRem("Imp-Total") = CDbl(Matriz(5, i))
            ItRem.Update
            '---------------------------------------------
            'Actualizo stock de artículos
            'If Matriz(1, i) <> 0 Then
            If Matriz(8, i) = "A" Then
                Stock.Seek "=", Matriz(1, i)
                If Stock.NoMatch Then
                    MsgBox "No se pudo actualizar el stock del artículo " & Matriz(0, i), vbCritical
                Else
                    Stock.Edit
                    S = Stock("Stock-Act") - CDbl(Matriz(3, i))
                    If S < 0 Then
                        MsgBox "Se entregaron más artículos de los existentes en stock!", vbCritical, Trim(Matriz(0, i))
                        Stock("Stock-Act") = 0
                    Else
                        Stock("Stock-Act") = Stock("Stock-Act") - CDbl(Matriz(3, i))
                    End If
                    Stock.Update
                    Hay = Stock("Stock-Act")
                    '------------------------------------
                    'Actualizo stock histórico
                    HiStock.Seek "=", Date, Matriz(1, i)
                    If HiStock.NoMatch Then
                        HiStock.AddNew
                        HiStock("Fecha") = Date
                        HiStock("Articulo") = Matriz(1, i)
                        HiStock("Lista") = gListaC
                    Else
                        HiStock.Edit
                    End If
                    HiStock("Stock") = Hay
                    HiStock.Update
                End If
            
                StoA.Seek "=", Matriz(1, i)
                If StoA.NoMatch Then
                    StoA.AddNew
                    StoA("Articulo") = Matriz(1, i)
                    StoA("Cantidad") = Hay
                    StoA("Fecha") = DateText1
                    StoA.Update
                Else
                    StoA.Edit
                    Can = StoA("Cantidad") - CDbl(Matriz(3, i))
                    If Can < 0 Then Can = 0
                    StoA("Cantidad") = Can
                    If DateValue(DateText1) > DateValue(StoA("Fecha")) Then StoA("Fecha") = DateText1
                    StoA.Update
                End If
            
                MovA.AddNew
                MovA("Articulo") = Matriz(1, i)
                MovA("Cantidad") = CDbl(Matriz(3, i))
                MovA("Fecha") = DateText1
                MovA("Remito") = 0
                MovA("Lote_Prod") = 0
                MovA("IdRem_Obra") = IntText1
                MovA("Tipo_mov") = "O"
                MovA("Sentido") = "S"
                MovA.Update
            End If
            
            'Actualizo stock de materiales
            'If Matriz(2, i) <> 0 Then
            If Matriz(8, i) = "M" Then
                StoMP.Seek "=", Matriz(2, i)
                If StoMP.NoMatch Then
                    StoMP.AddNew
                    StoMP("Material") = Matriz(2, i)
                    StoMP("Cantidad") = CDbl(Matriz(3, i))
                    StoMP("Fecha") = DateText1
                    StoMP.Update
                Else
                    StoMP.Edit
                    Can = StoMP("Cantidad") - CDbl(Matriz(3, i))
                    If Can < 0 Then Can = 0
                    StoMP("Cantidad") = Can
                    If DateValue(DateText1) > DateValue(StoMP("Fecha")) Then StoMP("Fecha") = DateText1
                    StoMP.Update
                End If
            
                MovMP.AddNew
                MovMP("Material") = Matriz(2, i)
                MovMP("IdUnidad") = Matriz(7, i)
                MovMP("Cantidad") = CDbl(Matriz(3, i))
                MovMP("Fecha") = DateText1
                MovMP("Remito") = 0
                MovMP("Lote_Prod") = 0
                MovMP("IdRem_Obra") = IntText1
                MovMP("Tipo_mov") = "O"
                MovMP("Sentido") = "S"
                MovMP.Update
            End If
            
            'Y actualizo stock de materiales x formula de Hº elaborado
            If Matriz(8, i) = "H" Then
                'Traigo insumos (unidades?)
                qIns!Art = Matriz(1, i)
                Set sIns = qIns.OpenRecordset(dbOpenSnapshot)
                If sIns.RecordCount > 0 Then
                    sIns.MoveFirst
                    Do Until sIns.EOF
                        CantidadVendida = CDbl(Matriz(3, i))
                        MatUsado = sIns("Cantidad") * CantidadVendida
                        'Actualizo stock material
                        StoMP.Seek "=", sIns("Material")
                        If StoMP.NoMatch Then
                            StoMP.AddNew
                            StoMP("Material") = sIns("Material")
                            StoMP("IdUnidad") = sIns("IdUnidad")
                            StoMP("Cantidad") = 0   'porque si no había no puedo restar
                            StoMP("Fecha") = DateText1
                            StoMP.Update
                        Else
                            StoMP.Edit
                            StoMP("Cantidad") = IIf(StoMP("Cantidad") - MatUsado < 0, 0, StoMP("Cantidad") - MatUsado)
                            If DateValue(DateText1) > DateValue(StoMP("Fecha")) Then StoMP("Fecha") = DateText1
                            StoMP.Update
                        End If
                        MovMP.AddNew
                        MovMP("Material") = sIns("Material")
                        MovMP("IdUnidad") = sIns("IdUnidad")
                        MovMP("Cantidad") = MatUsado * (-1)
                        If IsDate(DateText1) Then MovMP("Fecha") = DateText1
                        MovMP("Remito") = 0
                        MovMP("IdRem_Obra") = IntText1
                        MovMP("IdRem_Vta") = 0
                        MovMP("Lote_Prod") = 0
                        MovMP("Tipo_mov") = "O"  'Remito por Obra
                        MovMP("Sentido") = "S"
                        MovMP.Update
                        
                        sIns.MoveNext
                    Loop
                End If
            End If
        End If
    Next i
    
    'DBEngine.CommitTrans
    MsgBox "Remito Nº: " & IntText1, 64
    '-------------------
    
    'x ahora no imprimo
    
    'Llamo a pantalla de Impresión
    'gDeuda = Val(IntText1)
    'ImpYaRO.Show 1
    '------------------- <Fin> ---------------------------
     Command3D2_Click
    Exit Sub

ErrorHandler:
    MsgBox "Operación Anulada", 16
    'DBEngine.Rollback
     Command3D2_Click
    Exit Sub
End Sub

Private Sub Limpiar()
    op = ""
    Label1.Visible = False
    IntText1.Locked = False: IntText1.Text = 0
    Text1 = 0
    Text10 = ""
    Text11 = ""
    Text12 = ""
    Text13 = ""
    Text13.Enabled = False
    Check1.Value = 0
    Combo1.Clear: Combo1.Text = "": Combo1.Tag = ""
    BorroFechaL DateText1
    BorroFechaL DateText2
    '-------------------------------
    Command3D1.Enabled = False
    Command3D2.Enabled = False
    Command3D3.Enabled = False
    Command3D4.Enabled = True
    '-------------------------------
    Text7 = ""
    Text8 = "0.00"
    Text9 = ""
    Text2 = ""
    Combo3.Clear: Combo3.Tag = "": Combo3.Text = ""
    Combo4.Clear: Combo4.Tag = "": Combo4.Text = ""
    Combo5.Clear: Combo5.Tag = "": Combo5.Text = ""
    Combo2.Clear: Combo2.Tag = "": Combo2.Text = ""
    Label17.Caption = ""
    ApagarCampos
    Command2.Enabled = False
    Command3.Enabled = False
    Command4.Enabled = False

    mFils = -1
    mCols = 9
    Erase Matriz
    DBGrid1.Enabled = False
    DBGrid1.Refresh
    CurFrame = 1
    TabStrip1.Tabs(1).Selected = True
    Frame1(0).Visible = True
    Frame1(1).Visible = False
End Sub


Private Sub TraerDatos()
    Command3D1.Enabled = True
    Command3D2.Enabled = True
    Command3D3.Enabled = True
    Command3D4.Enabled = False
    '-------------------------------------------------------
    'Campos <<<
    IntText1 = Remito("IdRemito")
    Traigo Me, Obra, "IdObra", Remito("IdObra"), "Descripcion", Combo1
    DatosObra
    If Remito("Numero") <> "" Then Text1.Text = Format(Remito("Numero"), "00000000")
    If IsDate(Remito("Fecha")) Then DateText1.Text = Format(Remito("Fecha"), "dd/mm/yyyy")
    If Remito("Imp-Total") <> "" Then Text8.Text = ADecimal(gbSepDec, Remito("Imp-Total"))
    If Remito("Bultos") <> "" Then Text10.Text = Remito("Bultos")
    Traigo Me, Transp, "Codigo", Remito("Transportista"), "Razon-Social", Combo2
    If Remito("Chofer") <> "" Then Text11.Text = Remito("Chofer")
    If Remito("Patente") <> "" Then Text12.Text = Remito("Patente")
    If Remito("No-facturar") = "V" Then Check1.Value = 1
    Command4.Enabled = True
    If Val(Text1) > 0 Then
        'Remito ya impreso. No se puede borrar
       ' Command3D1.Enabled = False
        Command3D3.Enabled = False
    End If
End Sub

Private Sub ValidarDatos()
    If mFils <= 0 Then
        EncontroVal = 1
        MsgBox "No hay artículos seleccionados", vbExclamation
        Exit Sub
    End If
    Hay = 0
    For i = 0 To mFils - 1
        If CDbl(Matriz(3, i)) > 0 Then
            Hay = 1
            Exit For
        End If
    Next i
    If Hay = 0 Then
        EncontroVal = 1
        MsgBox "No hay artículos seleccionados", vbExclamation
        Exit Sub
    End If
    Valido Me, Obra, "Descripcion", Combo1.Text, "IdObra", Combo1
    If EncontroVal = 1 Then
        Combo1.Text = ""
        Combo1.Tag = ""
        Combo1.SetFocus
        Exit Sub
    End If
    If Not IsDate(DateText1) Then
        BorroFechaL DateText1
        EncontroVal = 1
        DateText1.SetFocus
        Exit Sub
    End If
    If Combo2.Text <> "" Then
        Valido Me, Transp, "Razon-Social", Combo2.Text, "Codigo", Combo2
        If EncontroVal = 1 Then
            Combo2.Text = ""
            Combo2.Tag = ""
            Combo2.SetFocus
            Exit Sub
        End If
    Else
        Combo2.Tag = ""
    End If
End Sub
Private Sub ValidarItem()
    If Combo3.Text <> "" Then
        Valido Me, Artic, "Identificacion", Combo3.Text, "Codigo", Combo3
        If EncontroVal = 1 Then
            Combo3.Text = ""
            Combo3.Tag = ""
            Combo3.SetFocus
            Exit Sub
        Else
            Combo4.Text = "": Combo4.Tag = ""
            Combo5.Text = "": Combo5.Tag = ""
        End If
    End If
    If Combo4.Text <> "" Then
        Valido Me, Mater, "Descripcion", Combo4.Text, "Codigo", Combo4
        If EncontroVal = 1 Then
            Combo4.Text = ""
            Combo4.Tag = ""
            Combo4.SetFocus
            Exit Sub
        Else
            Combo3.Text = "": Combo3.Tag = ""
            Combo5.Text = "": Combo5.Tag = ""
        End If
    End If
    If Combo5.Text <> "" Then
        Valido Me, Artic, "Identificacion", Combo5.Text, "Codigo", Combo5
        If EncontroVal = 1 Then
            Combo5.Text = ""
            Combo5.Tag = ""
            Combo5.SetFocus
            Exit Sub
        Else
            Combo3.Text = "": Combo3.Tag = ""
            Combo4.Text = "": Combo4.Tag = ""
        End If
    End If
    
    If Combo3.Tag = "" And Combo4.Tag = "" And Combo5.Tag = "" Then
        EncontroVal = 1
        Combo3.SetFocus
        Exit Sub
    End If

    If IsNumeric(Text7) Then
        If CDbl(Text7) <= 0 Then
            EncontroVal = 1
            Text7.SetFocus
            Exit Sub
        End If
    Else
        EncontroVal = 1
        Text7.SetFocus
        Exit Sub
    End If
    If IsNumeric(Text9) Then
        If CDbl(Text9) < 0 Then
            EncontroVal = 1
            Text9.SetFocus
            Exit Sub
        End If
    Else
        EncontroVal = 1
        Text9.SetFocus
        Exit Sub
    End If
End Sub

Private Sub Verificar()
    Remito.Index = "Nro-Int"
    Remito.Seek "=", IntText1
    If Not Remito.NoMatch Then
        If Remito("Estado") = "F" Then
            EncontroVal = 1
            MsgBox "El remito ya fue facturado. No puede borrarse", vbCritical
            Exit Sub
        End If
    End If
End Sub

Private Sub Combo1_GotFocus()
    Foco Combo1
End Sub


Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo1, "Obras", "Descripcion", "IdObra", 2, "", Obra '<<<
        If Combo1.Tag <> "" Then
            DatosObra
            DateText1.SetFocus
        End If
    End If
End Sub



Private Sub Combo2_GotFocus()
     Foco Combo2
End Sub


Private Sub Combo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo2.Text <> "" Then
            BCombo Me, Combo2, "Transportistas", "Razon-Social", "Codigo", 2, "", Transp '<<<
            If Combo2.Tag <> "" Then Text11.SetFocus
        Else
            Text11.SetFocus
        End If
    End If
End Sub


Private Sub Combo3_GotFocus()
     Foco Combo3
End Sub


Private Sub Combo3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo3.Text <> "" Then
            BCombo Me, Combo3, "Articulos", "IDENTIFICACION", "CODIGO", 2, "Prod_Elaborado = 'N'", Artic '<<<
            If Combo3.Tag <> "" Then Text7.SetFocus
        Else
            Combo4.SetFocus
        End If
    End If
End Sub



Private Sub Combo4_GotFocus()
    Foco Combo4
End Sub


Private Sub Combo4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo4.Text <> "" Then
            BCombo Me, Combo4, "Materiales", "Descripcion", "CODIGO", 2, "", Mater '<<<
            If Combo4.Tag <> "" Then
                Text2.Text = Mater("IdUnidad")
                Text7.SetFocus
            End If
        Else
            If Combo3.Tag = "" Then
                Combo3.SetFocus
            Else
                Text7.SetFocus
            End If
        End If
    End If
End Sub


Private Sub Combo5_GotFocus()
    Foco Combo5
End Sub

Private Sub Combo5_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo5.Text <> "" Then
            BCombo Me, Combo5, "Articulos", "IDENTIFICACION", "CODIGO", 2, "Prod_Elaborado = 'S'", Artic '<<<
            If Combo5.Tag <> "" Then Text7.SetFocus
        End If
    End If
End Sub


Private Sub Command1_Click()
    op = "A"
    PrenderCampos
    ApagarBotones
    Label17.Caption = "Agregando ..."
    Combo4.SetFocus
End Sub

Private Sub Command2_Click()
    op = "A"
    PrenderCampos
    ApagarBotones
    Label17.Caption = "Agregando ..."
    Combo3.SetFocus
End Sub

Private Sub Command3_Click()
    op = "B"
    Label17.Caption = "Eliminando ..."
    Text13.Enabled = True
    Text13.Text = ""
    Text13.SetFocus
End Sub


Private Sub Command3D1_Click()
    EncontroVal = 0
    ValidarDatos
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
    Verificar
    If EncontroVal = 0 Then
        res = MsgBox("¿ Confirma borrar el Remito ?", 36)
        If res = 6 Then
    '        On Error GoTo ErrorHandlerB
    '        DBengine.BeginTrans
            'Hago el proceso contrario
            Stock.Index = "Articulo"
            HiStock.Index = "Fecha+Art"
            For i = 0 To mFils - 1
                'Actualizo stock
                'If Matriz(1, i) <> 0 Then
                If Matriz(8, i) = "A" Then
                    Stock.Seek "=", Matriz(1, i)
                    If Stock.NoMatch Then
                        MsgBox "No se pudo actualizar el stock del artículo " & Matriz(0, i), vbCritical
                    Else
                        Stock.Edit
                        Stock("Stock-Act") = Stock("Stock-Act") + CDbl(Matriz(3, i))
                        Stock.Update
                        Hay = Stock("Stock-Act")
                        '------------------------------------
                        'Actualizo stock histórico
                        HiStock.Seek "=", Date, Matriz(1, i)
                        If HiStock.NoMatch Then
                            HiStock.AddNew
                            HiStock("Fecha") = Date
                            HiStock("Articulo") = Matriz(1, i)
                            HiStock("Lista") = gListaC
                        Else
                            HiStock.Edit
                        End If
                        HiStock("Stock") = Hay
                        HiStock.Update
                    End If
                    
                    StoA.Seek "=", Matriz(1, i)
                    If StoA.NoMatch Then
                        StoA.AddNew
                        StoA("Articulo") = Matriz(1, i)
                        StoA("Cantidad") = Hay
                        StoA("Fecha") = DateText1
                        StoA.Update
                    Else
                        StoA.Edit
                        Can = StoA("Cantidad") + CDbl(Matriz(3, i))
                        StoA("Cantidad") = Can
                        If DateValue(DateText1) > DateValue(StoA("Fecha")) Then StoA("Fecha") = DateText1
                        StoA.Update
                    End If
                End If
            Next i
            
            'Actualizo stock de materiales
            Set rststk = DB.OpenRecordset("SELECT Material, Cantidad FROM Stock_MP_Mov where IDREM_VTA = " & IntText1)
            If rststk.RecordCount > 0 Then
                rststk.MoveFirst
                Do Until rststk.EOF
                    StoMP.Seek "=", rststk("Material")
                    If StoMP.NoMatch Then
                        StoMP.AddNew
                        StoMP("Material") = rststk("Material")
                        StoMP("Cantidad") = Abs(rststk("Cantidad"))
                        StoMP("Fecha") = DateText1
                        StoMP.Update
                    Else
                        StoMP.Edit
                        Can = StoMP("Cantidad") + Abs(rststk("Cantidad"))
                        StoMP("Cantidad") = Can
                        If DateValue(DateText1) > DateValue(StoMP("Fecha")) Then StoMP("Fecha") = DateText1
                        StoMP.Update
                    End If
                
                    rststk.MoveNext
                Loop
            End If
            Set rststk = Nothing
                        
            DB.Execute "Delete * from [REMITOS_OBRA] where [IDREMITO] = " & IntText1
            DB.Execute "Delete * from [REMITOS_OBRA_ITEMS] where [IDREMITO] = " & IntText1
            DB.Execute "Delete * from STOCK_ART_MOV where IDREM_OBRA = " & IntText1
            DB.Execute "Delete * from STOCK_MP_MOV where IDREM_OBRA = " & IntText1
            
     '       DBEngine.CommitTrans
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
    BusqRem.Show 1
    If gOC > 0 Then
        IntText1 = gOC
         IntText1_KeyPress (13)
    End If
End Sub


Private Sub Command4_Click()
    'por ahora no imprimo
    Exit Sub
    
    
    
    If InStr(Permiso, "I") = 0 Then
        MsgBox "No tiene autorización para Imprimir", vbCritical
        Exit Sub
    End If
    
    If Val(Text1) > 0 Then
        r = MsgBox("Remito ya impreso. ¿Continúa?", vbYesNo)
        If r <> 6 Then Exit Sub
    End If
    gDeuda = Val(IntText1)
    ImpYaRO.Show 1
    Command3D2_Click
End Sub

Private Sub Command6_Click()
    Combo3.Clear: Combo3.Text = "": Combo3.Tag = ""
    Combo4.Clear: Combo4.Text = "": Combo4.Tag = ""
    Combo5.Clear: Combo5.Text = "": Combo5.Tag = ""
    Text7 = ""
    Text9 = ""
    Text2 = ""
    ApagarCampos
    PrenderBotones
End Sub

Private Sub Command7_Click()
    op = "M"
    Label17.Caption = "Modificando ..."
    Text13.Enabled = True
    Text13.Text = ""
    Text13.SetFocus
End Sub

Private Sub Command9_Click()
    op = "A"
    PrenderCampos
    ApagarBotones
    Label17.Caption = "Agregando ..."
    Combo5.SetFocus
End Sub

Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText1 <> "" Then
            If IsDate(DateText1) Then
                Text10.SetFocus
            Else
                BorroFechaL DateText1
            End If
        End If
    End If
End Sub


Private Sub DateText2_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub


Private Sub DBGrid1_AfterColUpdate(ByVal ColIndex As Integer)
    If ColIndex = 3 Then
        If DBGrid1.Columns(6).Value = mFils - 1 Then
            SendKeys "{UP}", True
        Else
            SendKeys "{DOWN}", True
        End If
        'Parche trucho
        If DBGrid1.Columns(6).Value = 0 Then
            Matriz(3, i) = DBGrid1.Columns(3).Value
            Matriz(5, i) = DBGrid1.Columns(5).Value
        End If
    End If
End Sub

Private Sub DBGrid1_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
    If ColIndex = 3 Then
        If Not IsNumeric(DBGrid1.Columns(3).Value) Then
            Cancel = True
            MsgBox "Debe ingresar un valor numérico"
        Else
            'ESTO LO CAMBIO PORQUE PUEDE ENTREGAR MAS DE LO PEDIDO
'            If Val(DBGrid1.Columns(3).Value) > Val(DBGrid1.Columns(2).Value) Then
          '      Cancel = True
               ' MsgBox "Debe ingresar una cantidad menor"
                '----------------
 '           Else
                'Resto del total el valor anterior
                Text8 = CDbl(Text8) - CDbl(DBGrid1.Columns(5).Value)
                'Calculo el subtotal de la fila
                DBGrid1.Columns(5).Value = DBGrid1.Columns(3).Value * DBGrid1.Columns(4).Value
                'Sumo al total general
                Text8 = CDbl(Text8) + CDbl(DBGrid1.Columns(5).Value)
  '          End If
        End If
    End If
End Sub


Private Sub DBGrid1_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
     LeoDatos ByVal RowBuf, StartLocation, ByVal ReadPriorRows
End Sub


Private Sub DBGrid1_UnboundWriteData(ByVal RowBuf As MSDBGrid.RowBuffer, WriteLocation As Variant)
     EscriboDatos ByVal RowBuf, WriteLocation
End Sub

Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Consultar", vbCritical
        Unload Me
    End If
End Sub

Private Sub Form_Load()
    Set Obra = DB.OpenRecordset("Obras")
    Set Transp = DB.OpenRecordset("Transportistas")
    Set Artic = DB.OpenRecordset("Articulos")
    Set Mater = DB.OpenRecordset("Materiales")
    Set Remito = DB.OpenRecordset("Remitos_Obras")
    Set ItRem = DB.OpenRecordset("Remitos_Obras_Items")
    Set Contador = DB.OpenRecordset("Contador_Rem_Obras")
    Set Stock = DB.OpenRecordset("Stocks")
    Set HiStock = DB.OpenRecordset("Stock Historico")
    Set StoA = DB.OpenRecordset("Stock_Art")
        StoA.Index = "Articulo"
    Set MovA = DB.OpenRecordset("Stock_Art_Mov")
    Set StoMP = DB.OpenRecordset("Stock_MP")
        StoMP.Index = "Material"
    Set MovMP = DB.OpenRecordset("Stock_MP_Mov")
    Set qIns = DB.QueryDefs("Detalle_Insumos")

    Limpiar
    Permiso = qPermisos(ByVal gbNivel, "PED02")
End Sub
Private Sub Renumerar()
    For i = 0 To mFils - 1
        Matriz(6, i) = i
    Next i
End Sub


Private Sub ApagarBotones()
    Command2.Enabled = False
    Command3.Enabled = False
    Command7.Enabled = False
End Sub


Private Sub PrenderCampos()
    Text7.Enabled = True
    Text9.Enabled = True
    Combo3.Enabled = True
    Combo4.Enabled = True
    Combo5.Enabled = True
    
    Command6.Enabled = True
End Sub


Private Sub ApagarCampos()
    Text7.Enabled = False
    Text9.Enabled = False
    Combo3.Enabled = False
    Combo4.Enabled = False
    Combo5.Enabled = False
    
    Command6.Enabled = False
End Sub


Sub LlenarGrid()
    Screen.MousePointer = 11
    mCols = 9
    mFils = -1
    Erase Matriz
    Set Snp = Nothing
    xCons = "Items_Remito_Obra"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Nro = IntText1
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils = Snp.RecordCount
        ReDim Matriz(mCols, mFils)
        For i = 0 To mFils - 1
            If Snp("Tipo_Mat") = "A" Or Snp("Tipo_Mat") = "H" Then
                Matriz(0, i) = Snp("Identificacion")
                Matriz(1, i) = Snp("Articulo")
                Matriz(2, i) = 0
            End If
            If Snp("Tipo_Mat") = "M" Then
                Matriz(0, i) = Snp("Descripcion")
                Matriz(1, i) = 0
                Matriz(2, i) = Snp("Material")
            End If
            Matriz(3, i) = Snp("Cantidad")
            Matriz(4, i) = ADecimal(gbSepDec, Snp("Imp-Unit"))
            Matriz(5, i) = ADecimal(gbSepDec, Snp("Imp-Total"))
            Matriz(6, i) = i
            Matriz(7, i) = Snp("IdUnidad")
            Matriz(8, i) = Snp("Tipo_Mat")
            If i < mFils - 1 Then Snp.MoveNext
        Next i
    End If
    DBGrid1.Enabled = True
    DBGrid1.Refresh
    Screen.MousePointer = 0
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Erase Matriz
End Sub


Private Sub IntText1_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub IntText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(IntText1) Then
            Remito.Index = "IdRemito"
            Remito.Seek "=", IntText1
            If Remito.NoMatch Then
                IntText1.Text = 0
                IntText1.Locked = True
                Alta
                Exit Sub
            Else
                IntText1.Locked = True
                Label1.Visible = False
                TraerDatos
                LlenarGrid
                PrenderBotones
                Command3D2.SetFocus
            End If
        Else
            IntText1 = 0
        End If
    End If
End Sub


Private Sub TabStrip1_Click()
    If TabStrip1.SelectedItem.Index = CurFrame Then Exit Sub    'No necesita cambiar el marco.
    ' Oculta el marco antiguo y muestra el nuevo.
    Frame1(TabStrip1.SelectedItem.Index - 1).Visible = True
    Frame1(CurFrame - 1).Visible = False
    ' Establece CurFrame al nuevo valor.
    CurFrame = TabStrip1.SelectedItem.Index
End Sub


Private Sub PrenderBotones()
    Command2.Enabled = True
    Command3.Enabled = True
    Command7.Enabled = True
End Sub




Private Sub Text10_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text10) Then
            If CDbl(Text10) > 0 Then Combo2.SetFocus
        Else
            Text10 = ""
        End If
    End If
End Sub


Private Sub Text11_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text12.SetFocus
    End If
End Sub


Private Sub Text12_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TabStrip1.Tabs(2).Selected = True
    End If
End Sub


Private Sub Text13_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text13.Text = "" Then Exit Sub
        If Not IsNumeric(Text13.Text) Then
            Text13.Text = ""
            Exit Sub
        End If
        If Val(Text13.Text) <= 0 Then
            Text13.Text = ""
            Exit Sub
        End If
        If Val(Text13.Text) > mFils Then
            Text13.Text = ""
            Exit Sub
        End If
        
        Fila = Val(Text13.Text) - 1
               
        If op = "B" Or op = "M" Then
            Text8.Text = Format(CDbl(Text8.Text) - CDbl(Matriz(5, Fila)), "###,##0.000")
        End If
                
        'If Matriz(1, Fila) <> 0 Then
        If Matriz(8, Fila) = "A" Then
            Combo3.Text = Matriz(0, Fila)
            Combo3.Tag = Matriz(1, Fila)
            Combo4.Text = "": Combo4.Tag = ""
            Combo5.Text = "": Combo5.Tag = ""
        End If
        'If Matriz(2, Fila) <> 0 Then
        If Matriz(8, Fila) = "M" Then
            Combo4.Text = Matriz(0, Fila)
            Combo4.Tag = Matriz(2, Fila)
            Combo3.Text = "": Combo3.Tag = ""
            Combo5.Text = "": Combo5.Tag = ""
        End If
        If Matriz(8, Fila) = "H" Then
            Combo5.Text = Matriz(0, Fila)
            Combo5.Tag = Matriz(1, Fila)
            Combo4.Text = "": Combo4.Tag = ""
            Combo3.Text = "": Combo3.Tag = ""
        End If
        Text7.Text = Matriz(3, Fila)
        Text9.Text = Matriz(4, Fila)
                
        If op = "B" Then
            res = MsgBox("¿Confirma el borrado de " & Matriz(0, Fila) & " ?", 36)
            If res = 6 Then
                
                BorroFilaM DBGrid1, ByVal Fila, Matriz, mFils, mCols
                Renumerar
                
                DBGrid1.Refresh
            End If
            Text12.Text = "": Text12.Enabled = False
            op = ""
            Fila = -1
            
            Combo3.Text = "": Combo3.Tag = ""
            Combo4.Text = "": Combo4.Tag = ""
            Combo5.Text = "": Combo5.Tag = ""
            Text11.Text = ""
            Text7.Text = ""
            Text9.Text = ""
            
            Text13 = ""
            
            If Command2.Enabled = True Then Command2.SetFocus
        Else
          '  Text8 = Format(CDbl(Text8) - CDbl(Matriz(5, Fila)), "###,##0.000")
            PrenderCampos
            Combo3.SetFocus
        End If
    End If
End Sub









Private Sub Text7_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text7) Then
            If CDbl(Text7) > 0 Then
                Text9.SetFocus
            End If
        Else
            Text7 = ""
        End If
    End If
End Sub


Private Sub Text9_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text9.Text) Then
            If CDbl(Text9.Text) >= 0 Then
                EncontroVal = 0
                ValidarItem
                If EncontroVal = 0 Then
                    AgregarItem
                    Combo3.Clear: Combo3.Text = "": Combo3.Tag = ""
                    Combo4.Clear: Combo4.Text = "": Combo4.Tag = ""
                    Combo5.Clear: Combo5.Text = "": Combo5.Tag = ""
                    Text7.Text = ""
                    Text9.Text = ""
                    Text2.Text = ""
                End If
            End If
        Else
            Text9.Text = ""
        End If
    End If
End Sub


