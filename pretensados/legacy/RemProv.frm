VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "comctl32.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form RemProv 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Remitos de Proveedores"
   ClientHeight    =   7035
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9345
   Icon            =   "RemProv.frx":0000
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
      TabIndex        =   36
      Top             =   600
      Width           =   8655
      Begin VB.TextBox Text12 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   4080
         TabIndex        =   45
         Text            =   "0"
         Top             =   3480
         Width           =   495
      End
      Begin VB.CommandButton Command2 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   120
         Picture         =   "RemProv.frx":23D2
         Style           =   1  'Graphical
         TabIndex        =   11
         ToolTipText     =   "Agregar material"
         Top             =   3360
         Width           =   855
      End
      Begin VB.CommandButton Command1 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   1080
         Picture         =   "RemProv.frx":295C
         Style           =   1  'Graphical
         TabIndex        =   12
         ToolTipText     =   "Modificar material"
         Top             =   3360
         Width           =   855
      End
      Begin MSDBGrid.DBGrid DBGrid1 
         Height          =   3015
         Left            =   120
         OleObjectBlob   =   "RemProv.frx":2EE6
         TabIndex        =   10
         Top             =   240
         Width           =   8415
      End
      Begin VB.Frame Frame2 
         Height          =   855
         Left            =   0
         TabIndex        =   39
         Top             =   4200
         Width           =   8535
         Begin VB.TextBox Text11 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   4800
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   43
            Text            =   "Text11"
            Top             =   360
            Width           =   705
         End
         Begin VB.ComboBox Combo3 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   600
            Sorted          =   -1  'True
            TabIndex        =   15
            Text            =   "Combo3"
            Top             =   360
            Width           =   4095
         End
         Begin VB.TextBox Text9 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   6600
            MaxLength       =   50
            TabIndex        =   17
            Text            =   "0"
            Top             =   360
            Width           =   1305
         End
         Begin VB.TextBox Text7 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   5640
            MaxLength       =   50
            TabIndex        =   16
            Text            =   "0"
            Top             =   360
            Width           =   825
         End
         Begin VB.Label Label3 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Unidad"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   4920
            TabIndex        =   44
            ToolTipText     =   "Cantidad entregada"
            Top             =   120
            Width           =   510
         End
         Begin VB.Label Label13 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Material"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   600
            TabIndex        =   42
            Top             =   120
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
            Left            =   5640
            TabIndex        =   41
            ToolTipText     =   "Cantidad entregada"
            Top             =   120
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
            Left            =   6720
            TabIndex        =   40
            Top             =   120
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
         Left            =   6720
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   14
         Text            =   "0.00"
         Top             =   3480
         Width           =   1545
      End
      Begin VB.CommandButton Command3 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   2040
         Picture         =   "RemProv.frx":441C
         Style           =   1  'Graphical
         TabIndex        =   13
         ToolTipText     =   "Eliminar material"
         Top             =   3360
         Width           =   855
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
         TabIndex        =   37
         Top             =   4040
         Width           =   720
      End
      Begin VB.Label Label19 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "#"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   3840
         TabIndex        =   46
         Top             =   3480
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
         Left            =   5640
         TabIndex        =   38
         Top             =   3480
         Width           =   975
      End
   End
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   5055
      Index           =   0
      Left            =   720
      TabIndex        =   20
      Top             =   720
      Width           =   8055
      Begin VB.TextBox Text10 
         Height          =   285
         Left            =   5880
         MaxLength       =   50
         TabIndex        =   9
         Text            =   "0"
         ToolTipText     =   "Nro. impreso del remito"
         Top             =   4080
         Width           =   975
      End
      Begin VB.Frame Frame3 
         Caption         =   "  Datos del Proveedor  "
         Height          =   2295
         Left            =   120
         TabIndex        =   28
         Top             =   1200
         Width           =   7335
         Begin VB.TextBox Text3 
            Height          =   285
            Left            =   1440
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   5
            Text            =   "Text3"
            Top             =   1680
            Width           =   2655
         End
         Begin VB.TextBox Text6 
            Height          =   285
            Left            =   4800
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   6
            Text            =   "Text6"
            Top             =   1680
            Width           =   1935
         End
         Begin VB.TextBox Text2 
            Height          =   285
            Left            =   1440
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   2
            Text            =   "Text2"
            Top             =   960
            Width           =   5295
         End
         Begin VB.TextBox Text4 
            Height          =   285
            Left            =   1440
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   3
            Text            =   "Text4"
            Top             =   1320
            Width           =   2655
         End
         Begin VB.TextBox Text5 
            Height          =   285
            Left            =   4800
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   4
            Text            =   "Text5"
            Top             =   1320
            Width           =   1935
         End
         Begin VB.ComboBox Combo1 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   1440
            Sorted          =   -1  'True
            TabIndex        =   1
            Text            =   "Combo1"
            Top             =   480
            Width           =   5295
         End
         Begin VB.Label Label10 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Social"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   600
            TabIndex        =   35
            Top             =   645
            Width           =   435
         End
         Begin VB.Label Label9 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "I.V.A."
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   600
            TabIndex        =   34
            Top             =   1680
            Width           =   390
         End
         Begin VB.Label Label11 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "CUIT"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   4320
            TabIndex        =   33
            Top             =   1680
            Width           =   375
         End
         Begin VB.Label Label8 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Dirección"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   600
            TabIndex        =   32
            Top             =   960
            Width           =   675
         End
         Begin VB.Label Label6 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Teléfono"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   600
            TabIndex        =   31
            Top             =   1320
            Width           =   630
         End
         Begin VB.Label Label5 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Fax"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   4320
            TabIndex        =   30
            Top             =   1320
            Width           =   255
         End
         Begin VB.Label Label7 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Razón"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   600
            TabIndex        =   29
            Top             =   435
            Width           =   465
         End
      End
      Begin VB.TextBox Text1 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   7
         Text            =   "0"
         ToolTipText     =   "Nro. impreso del remito"
         Top             =   4080
         Width           =   975
      End
      Begin VB.TextBox IntText1 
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
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   1560
         TabIndex        =   0
         Text            =   "0"
         ToolTipText     =   "Número Interno"
         Top             =   480
         Width           =   1215
      End
      Begin MSMask.MaskEdBox DateText1 
         Height          =   300
         Left            =   3720
         TabIndex        =   8
         ToolTipText     =   "Fecha del remito"
         Top             =   4080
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
         Caption         =   "Bultos"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   5280
         TabIndex        =   27
         Top             =   4080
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
         Left            =   3120
         TabIndex        =   26
         Top             =   4080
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
         Left            =   720
         TabIndex        =   25
         Top             =   4080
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
         Left            =   3120
         TabIndex        =   23
         Top             =   480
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
         Left            =   720
         TabIndex        =   22
         Top             =   480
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
         Left            =   5160
         TabIndex        =   21
         Top             =   480
         Visible         =   0   'False
         Width           =   1920
      End
   End
   Begin VB.Frame Frame4 
      Height          =   855
      Left            =   240
      TabIndex        =   24
      Top             =   6000
      Width           =   8895
      Begin VB.CommandButton Command3D2 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   1560
         Picture         =   "RemProv.frx":49A6
         Style           =   1  'Graphical
         TabIndex        =   49
         ToolTipText     =   "Cancelar las modificaciones"
         Top             =   240
         Width           =   810
      End
      Begin VB.CommandButton Command3D1 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   720
         Picture         =   "RemProv.frx":4CB0
         Style           =   1  'Graphical
         TabIndex        =   48
         ToolTipText     =   "Guardar los cambios"
         Top             =   240
         Width           =   810
      End
      Begin VB.CommandButton Command3D3 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   2400
         Picture         =   "RemProv.frx":4D31
         Style           =   1  'Graphical
         TabIndex        =   47
         ToolTipText     =   "Borrar"
         Top             =   240
         Width           =   810
      End
      Begin VB.CommandButton Command3D4 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   7320
         Picture         =   "RemProv.frx":52BB
         Style           =   1  'Graphical
         TabIndex        =   18
         ToolTipText     =   "Consultar"
         Top             =   240
         Width           =   810
      End
   End
   Begin ComctlLib.TabStrip TabStrip1 
      Height          =   5655
      Left            =   240
      TabIndex        =   19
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
            Caption         =   "Materiales entregados"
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
Attribute VB_Name = "RemProv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim CurFrame As Integer
Dim Fila As Long
Dim Prov As Recordset
Dim TIva As Recordset
Dim MatP As Recordset
Dim Remito As Recordset
Dim ItRem As Recordset
Dim Contador As Recordset
Dim Stock As Recordset
Dim StMov As Recordset
Dim qChq As QueryDef
Dim sChq As Recordset

Dim RemBor()
Dim FilBor As Integer

Dim op As String * 1

Dim Permiso As String
Private Sub AgregarItem()
    ApagarCampos
    PrenderBotones
    
    If op = "A" Then
        If mFils < 0 Then mFils = 0
        mFils = mFils + 1
        ReDim Preserve Matriz(mCols, mFils)
        '-----------------------------------
        Matriz(0, mFils - 1) = Combo3.Text
        Matriz(1, mFils - 1) = Combo3.Tag
        Matriz(2, mFils - 1) = Text11
        Matriz(3, mFils - 1) = Text7
        Matriz(4, mFils - 1) = CDbl(Text9)
        Matriz(5, mFils - 1) = CDbl(Text7) * CDbl(Text9)
        Matriz(6, mFils - 1) = mFils
        Matriz(8, mFils - 1) = "S"  'Es un ítem nuevo
        Text8 = Format(CDbl(Text8) + CDbl(Matriz(5, mFils - 1)), "###,##0.000")
    Else
        Matriz(0, Fila) = Combo3.Text
        Matriz(1, Fila) = Combo3.Tag
        Matriz(2, Fila) = Text11
        Matriz(3, Fila) = Text7
        Matriz(4, Fila) = CDbl(Text9)
        Matriz(5, Fila) = CDbl(Text7) * CDbl(Text9)
        Matriz(8, Fila) = "S"  'Lo considero nuevo y paso el anterior como borrado
        '-----------------------------------
        Text8 = Format(CDbl(Text8) + CDbl(Matriz(5, Fila)), "###,##0.000")
    End If
    DBGrid1.Refresh
    DBGrid1.Enabled = True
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
    Command1.Enabled = True
    '-----------------------------------------------------
    Combo1.SetFocus '<<<
End Sub


Private Sub DatosProv()
    Prov.Index = "Codigo"
    Prov.Seek "=", Combo1.Tag
    If Not Prov.NoMatch Then
        If Prov("Direccion") <> "" Then Text2 = Prov("Direccion")
        If Prov("Telefono") <> "" Then Text4 = Prov("Telefono")
        If Prov("Fax") <> "" Then Text5 = Prov("Fax")
        Traigo Me, TIva, "Codigo", Prov("Iva"), "Descripcion", Text3
        If Prov("Cuit") <> "" Then Text6 = Prov("Cuit")
    End If
End Sub

Private Sub Guardar()
    If IntText1 = 0 Then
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
    
    'Deshabilito el handler porque sino no puedo actualizar stocks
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
        Remito("Nro-Int") = IntText1   '<<<
    Else
        Remito.Index = "Nro-Int"    '<<<
        Remito.Seek "=", Trim(IntText1)     '<<<
        Remito.Edit '<<<
    End If
    'Campos <<< --------------------------
    If IsDate(DateText1) Then
        Remito("Fecha") = DateText1
    Else
        Remito("Fecha") = Null
    End If
    Remito("Proveedor") = Trim(Combo1.Tag)
    Remito("Imp-Total") = CDbl(Text8)
    Remito("Numero") = Text1
    Remito("Bultos") = CDbl(Text10)
'    Remito("Estado") =
    Remito.Update  '<<<
    '---------------------------------------------
    Stock.Index = "Material"
    'Ítems
    If Label1.Visible = False Then
        'Borro los ítems viejos
        DB.Execute "Delete * from [REMITOS PRV ITEMS] where [NRO-REM]= " & IntText1
        'Borro mov. del remito
        DB.Execute "Delete * from [STOCK_MP_MOV] where [REMITO]= " & IntText1
    End If
    For i = 0 To mFils - 1
        If CDbl(Matriz(3, i)) > 0 Then
            ItRem.AddNew
            ItRem("Nro-Rem") = IntText1
            ItRem("Material") = Matriz(1, i)
            ItRem("Cantidad") = CDbl(Matriz(3, i))
            ItRem("Imp-Unit") = CDbl(Matriz(4, i))
            ItRem("Imp-Total") = CDbl(Matriz(5, i))
            ItRem("IdUnidad") = Matriz(2, i)
            ItRem.Update
            '---------------------------------------------
        End If
            'Me fijo si fue borrado para tenerlo en cuenta
        '    CantidadBorrada = 0
        '    For rb = 0 To FilBor - 1
        '        If RemBor(0, rb) = Val(Matriz(1, i)) Then
        '            CantidadBorrada = RemBor(1, rb)
        '        End If
        '    Next rb
        
        'Actualizo stock:
        'Si es un remito nuevo: SIEMPRE
        'Si ya existía: sólo los ítems agregados o modificados
        'los modificados figuran como uno borrado y otro nuevo
        
        If Label1.Visible = True Or Matriz(8, i) = "S" Then
            Stock.Seek "=", Matriz(1, i)
            If Stock.NoMatch Then
                Stock.AddNew
                Stock("Material") = Matriz(1, i)
                Stock("IdUnidad") = Matriz(2, i)
                Stock("Cantidad") = CDbl(Matriz(3, i))
                Stock("Fecha") = DateText1
                Stock.Update
            Else
    '            Can = Stock("Cantidad") - CantidadBorrada + CDbl(Matriz(3, i))
                Can = Stock("Cantidad") + CDbl(Matriz(3, i))
                If Can < 0 Then Can = 0
                Stock.Edit
                Stock("Cantidad") = Can
                If DateValue(DateText1) > DateValue(Stock("Fecha")) Then Stock("Fecha") = DateText1
                Stock.Update
            End If
        End If
        
        'Agrego el movimiento
        StMov.AddNew
        StMov("Material") = Matriz(1, i)
        StMov("IdUnidad") = Matriz(2, i)
        StMov("Cantidad") = Matriz(3, i)
        If IsDate(DateText1) Then StMov("Fecha") = DateText1
        StMov("Remito") = IntText1
        StMov("Tipo_Mov") = "R"  'Remito Prv
        StMov("Sentido") = "E"  'Entrada
        StMov.Update

    Next i
    
    'Ahora actualizo stock de los borrados
    For rb = 0 To FilBor - 1
        CantidadBorrada = RemBor(1, rb)
        
        Stock.Seek "=", RemBor(0, rb)
        If Not Stock.NoMatch Then
            Can = Stock("Cantidad") - CantidadBorrada
            If Can < 0 Then Can = 0
            Stock.Edit
            Stock("Cantidad") = Can
            If DateValue(DateText1) > DateValue(Stock("Fecha")) Then Stock("Fecha") = DateText1
            Stock.Update
        End If
    Next rb
    
    'DBEngine.CommitTrans
    MsgBox "Remito Nº: " & IntText1, 64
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
    Label1.Visible = False
    IntText1.Locked = False: IntText1.Text = 0
    Text1 = ""
    Text2 = ""
    Text3 = ""
    Text4 = ""
    Text5 = ""
    Text6 = ""
    Text10 = ""
    Combo1.Clear
    Combo1.Text = ""
    Combo1.Tag = ""
    BorroFechaL DateText1
    '-------------------------------
    Command3D1.Enabled = False
    Command3D2.Enabled = False
    Command3D3.Enabled = False
    Command3D4.Enabled = True
    '-------------------------------
    Text7.Text = ""
    Text8.Text = ADecimal(gbSepDec, Text8.Text)
    Text9.Text = ""
    Text11.Text = ""
    Combo3.Clear
    Combo3.Tag = ""
    Combo3.Text = ""
    Label17.Caption = ""
    ApagarCampos
    Command2.Enabled = False
    Command3.Enabled = False
    Command1.Enabled = False
    mFils = -1
    mCols = 9
    Erase Matriz
    DBGrid1.Enabled = False
    DBGrid1.Refresh
    Erase RemBor
    FilBor = -1
    
    Text12.Text = ""
    op = ""
    Fila = -1
    
    CurFrame = 1
    TabStrip1.Tabs(1).Selected = True
    Frame1(0).Visible = True
    Frame1(1).Visible = False
End Sub


Private Sub TraerDatos()
    Command3D1.Enabled = True
'    Command3D1.Enabled = False  'No modifico por el stock
    Command3D2.Enabled = True
    Command3D3.Enabled = True
    Command3D4.Enabled = False
    PrenderBotones
    '-------------------------------------------------------
    'Campos <<<
    IntText1 = Remito("Nro-Int")
    Traigo Me, Prov, "Codigo", Remito("Proveedor"), "Razon-Social", Combo1
    DatosProv
    If Remito("Numero") <> "" Then Text1.Text = Format(Remito("Numero"), "00000000")
    If IsDate(Remito("Fecha")) Then DateText1.Text = Format(Remito("Fecha"), "dd/mm/yyyy")
    If Remito("Imp-Total") <> "" Then Text8 = Format(Remito("Imp-Total"), "###,##0.000")
    If Remito("Bultos") <> "" Then Text10 = Remito("Bultos")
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
    Valido Me, Prov, "Razon-Social", Combo1.Text, "Codigo", Combo1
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
End Sub
Private Sub ValidarItem()
    Valido Me, MatP, "Descripcion", Combo3.Text, "Codigo", Combo3
    If EncontroVal = 1 Then
        Combo3.Text = ""
        Combo3.Tag = ""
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
        If CDbl(Text9) <= 0 Then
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
End Sub

Private Sub Combo1_GotFocus()
    Foco Combo1
End Sub


Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo1, "Proveedores", "Razon-Social", "Codigo", 2, "", Prov '<<
        If Combo1.Tag <> "" Then
            DatosProv
            Text1.SetFocus
        End If
    End If
End Sub



Private Sub Combo3_GotFocus()
    Foco Combo3
End Sub


Private Sub Combo3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo3, "Materiales", "Descripcion", "CODIGO", 2, "", MatP '<<<
        If Combo3.Tag <> "" Then
            If op = "A" Then
                If MatP("Pcio_Costo") <> "" Then Text9 = MatP("Pcio_Costo")
                If MatP("IdUnidad") <> "" Then Text11 = MatP("IdUnidad")
            End If
            Text7.SetFocus
        End If
    End If
End Sub



Private Sub Command1_Click()
    op = "M"
    Label17.Caption = "Modificando ..."
    Text12.Enabled = True
    Text12.Text = ""
    Text12.SetFocus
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
    Text12.Enabled = True
    Text12.Text = ""
    Text12.SetFocus
End Sub


Private Sub Command3D1_Click()
    EncontroVal = 0
    ValidarDatos
    If EncontroVal = 0 Then Guardar
End Sub


Private Sub Command3D2_Click()
    Limpiar
    IntText1.SetFocus
End Sub

Private Sub Command3D3_Click()
    If InStr(Permiso, "B") = 0 Then
        MsgBox "No tiene autorización para dar de Baja", vbCritical
        Exit Sub
    End If
    
    EncontroVal = 0
    Verificar
    If EncontroVal = 0 Then
        res = MsgBox("¿ Confirma borrar el Remito Nº " & Text1 & " ?", 36)
        If res = 6 Then
    '        On Error GoTo ErrorHandlerB
    '        DBengine.BeginTrans
            'Hago el proceso contrario
            Stock.Index = "Material"
            For i = 0 To mFils - 1
                'Actualizo stock
                Stock.Seek "=", Matriz(1, i)
                If Stock.NoMatch Then
                    MsgBox "No se pudo actualizar el stock del material " & Matriz(0, i), vbCritical
                Else
                    Stock.Edit
                    S = Stock("Cantidad") - CDbl(Matriz(7, i))
                    If S < 0 Then S = 0
                    Stock("Cantidad") = S
                    Stock.Update
                End If
            Next i
            
            DB.Execute "Delete * from [REMITOS PRV] where [NRO-INT] = " & IntText1
            DB.Execute "Delete * from [REMITOS PRV ITEMS] where [NRO-REM] = " & IntText1
            DB.Execute "Delete * from [STOCK_MP_MOV] where [REMITO]= " & IntText1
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
    MsgBox "Aún no implementado", vbCritical
    Exit Sub
    
    gOC = 0
    BusqRem.Show 1
    If gOC > 0 Then
        IntText1 = gOC
        IntText1_KeyPress 13
    End If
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

Private Sub ABorrados(Mat, Cant)
    'Agrego el ítem borrado para recomponer stock
    If FilBor = -1 Then FilBor = 0
    FilBor = FilBor + 1
    ReDim Preserve RemBor(2, FilBor)
            
    RemBor(0, FilBor - 1) = Mat
    RemBor(1, FilBor - 1) = Cant
End Sub

Private Sub Form_Load()
    Set Prov = DB.OpenRecordset("Proveedores")
    Set TIva = DB.OpenRecordset("Iva")
    Set MatP = DB.OpenRecordset("Materiales")
    Set Remito = DB.OpenRecordset("Remitos Prv")
    Set ItRem = DB.OpenRecordset("Remitos Prv Items")
    Set Contador = DB.OpenRecordset("Contador Remitos Prv")
    Set Stock = DB.OpenRecordset("Stock_MP")
    Set StMov = DB.OpenRecordset("Stock_MP_Mov")
    Limpiar
    Permiso = qPermisos(ByVal gbNivel, "MAT04")

End Sub
Private Sub Renumerar()
    For i = 0 To mFils - 1
        'Matriz(6, i) = i
        Matriz(6, i) = i + 1
    Next i
End Sub


Private Sub ApagarBotones()
    Command2.Enabled = False
    Command3.Enabled = False
    Command1.Enabled = False
End Sub


Private Sub PrenderCampos()
    Text7.Enabled = True
    Text9.Enabled = True
    Combo3.Enabled = True
End Sub


Private Sub ApagarCampos()
    Text7.Enabled = False
    Text9.Enabled = False
    Combo3.Enabled = False
End Sub


Sub LlenarGrid()
    Screen.MousePointer = 11
    mCols = 9
    mFils = -1
    Erase Matriz
    Set Snp = Nothing
    xCons = "Items Remito Prv"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Nro = IntText1
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils = Snp.RecordCount
        ReDim Matriz(mCols, mFils)
        For i = 0 To mFils - 1
            Matriz(0, i) = Snp("Descripcion")
            Matriz(1, i) = Snp("Material")
            Matriz(2, i) = Snp("IdUnidad")
            Matriz(3, i) = Snp("Cantidad")
            Matriz(4, i) = Snp("Imp-Unit")
            Matriz(5, i) = Snp("Imp-Total")
            'Matriz(6, i) = i
            Matriz(6, i) = i + 1
            Matriz(7, i) = Snp("Cantidad") 'Guardo la cantidad vieja x si modifica
            Matriz(8, i) = "N"  'Marco si son nuevos para retocar stock x si modifica
            If i < mFils - 1 Then Snp.MoveNext
        Next i
    End If
    DBGrid1.Enabled = True
    DBGrid1.Refresh
    Screen.MousePointer = 0
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Erase Matriz
    Erase RemBor
End Sub


Private Sub IntText1_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub IntText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(IntText1) Then
            Remito.Index = "Nro-Int"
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
    Command1.Enabled = True
    Command3.Enabled = True
End Sub




Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        DateText1.SetFocus
    End If
End Sub


Private Sub Text10_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text10 <> "" Then
            If IsNumeric(Text10) Then
                TabStrip1.Tabs(2).Selected = True
            Else
                Text10 = ""
            End If
        Else
            TabStrip1.Tabs(2).Selected = True
        End If
    End If
End Sub


Private Sub Text12_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text12.Text = "" Then Exit Sub
        If Not IsNumeric(Text12.Text) Then
            Text12.Text = ""
            Exit Sub
        End If
        If Val(Text12.Text) <= 0 Then
            Text12.Text = ""
            Exit Sub
        End If
        If Val(Text12.Text) > mFils Then
            Text12.Text = ""
            Exit Sub
        End If
        
        Fila = Val(Text12.Text) - 1
        
        Combo3.Text = Matriz(0, Fila)
        Combo3.Tag = Matriz(1, Fila)
        Text11.Text = Matriz(2, Fila)
        Text7.Text = Matriz(3, Fila)
        Text9.Text = Matriz(4, Fila)
                
        If op = "B" Then
            res = MsgBox("¿Confirma el borrado del artículo " & Matriz(0, Fila) & " ?", 36)
            If res = 6 Then
                Text8 = Format(CDbl(Text8) - CDbl(Matriz(5, Fila)), "###,##0.000")
                If IntText1.Text <> 0 And Matriz(8, Fila) = "N" Then
                    'Si está modificando el remito y si no es un ítem nuevo,
                    'sino no es necesario porque todavía no tocó el stock
                    ABorrados Matriz(1, Fila), Matriz(3, Fila)
                End If
                
                BorroFilaM DBGrid1, ByVal Fila, Matriz, mFils, mCols
                Renumerar
                
                DBGrid1.Refresh
            End If
            Text12.Text = "": Text12.Enabled = False
            op = ""
            Fila = -1
            
            Combo3.Text = "": Combo3.Tag = ""
            Text11.Text = ""
            Text7.Text = ""
            Text9.Text = ""
            
            If Command2.Enabled = True Then Command2.SetFocus
        Else
            Text8 = Format(CDbl(Text8) - CDbl(Matriz(5, Fila)), "###,##0.000")
            'Si modificó un ítem también lo paso como borrado para actualizar stock
            'pero sólo si no es un ítem nuevo
            If IntText1.Text <> 0 And Matriz(8, Fila) = "N" Then
                'Si está modificando el remito, sino no es necesario porque todavía no tocó el stock
                ABorrados Matriz(1, Fila), Matriz(3, Fila)
            End If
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
        If IsNumeric(Text9) Then
            Text9 = ADecimal(gbSepDec, Text9)
            If CDbl(Text9) > 0 Then
                EncontroVal = 0
                ValidarItem
                If EncontroVal = 0 Then
                    AgregarItem
                    Combo3.Clear
                    Combo3.Text = ""
                    Combo3.Tag = ""
                    Text7 = ""
                    Text9 = ""
                    Text11 = ""
                    Text12 = ""
                    op = ""
                    Fila = -1
                    If Command2.Enabled = True Then Command2.SetFocus
                End If
            End If
        Else
            Text9 = ""
        End If
    End If
End Sub


