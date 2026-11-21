VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.2#0"; "COMCTL32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form OrdenC 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Orden de Compra"
   ClientHeight    =   7035
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7965
   Icon            =   "OrdenC.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7035
   ScaleWidth      =   7965
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   5240
      Index           =   1
      Left            =   360
      TabIndex        =   40
      Top             =   550
      Width           =   7215
      Begin MSDBGrid.DBGrid DBGrid1 
         Height          =   2895
         Left            =   120
         OleObjectBlob   =   "OrdenC.frx":0442
         TabIndex        =   11
         Top             =   480
         Width           =   6975
      End
      Begin VB.Frame Frame5 
         Height          =   615
         Left            =   3360
         TabIndex        =   53
         Top             =   3360
         Width           =   855
         Begin VB.TextBox Text12 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   360
            TabIndex        =   55
            Text            =   "0"
            Top             =   240
            Width           =   375
         End
         Begin VB.Label Label20 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "#"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   120
            TabIndex        =   54
            Top             =   240
            Width           =   105
         End
      End
      Begin VB.CommandButton Command1 
         Appearance      =   0  'Flat
         Caption         =   "&Modificar"
         Height          =   375
         Left            =   2280
         TabIndex        =   52
         Top             =   3480
         Width           =   975
      End
      Begin VB.Frame Frame2 
         Height          =   855
         Index           =   0
         Left            =   120
         TabIndex        =   44
         Top             =   4200
         Width           =   6975
         Begin VB.ComboBox Combo3 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   240
            Sorted          =   -1  'True
            TabIndex        =   15
            Text            =   "Combo3"
            Top             =   360
            Width           =   4095
         End
         Begin VB.TextBox Text10 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1200
            MaxLength       =   50
            TabIndex        =   56
            Text            =   "0"
            Top             =   240
            Visible         =   0   'False
            Width           =   825
         End
         Begin VB.TextBox Text9 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   5400
            MaxLength       =   50
            TabIndex        =   17
            Text            =   "0"
            Top             =   360
            Width           =   1305
         End
         Begin VB.TextBox Text7 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   4440
            MaxLength       =   50
            TabIndex        =   16
            Text            =   "0"
            Top             =   360
            Width           =   825
         End
         Begin VB.Label Label13 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Artículo"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   240
            TabIndex        =   47
            Top             =   120
            Width           =   555
         End
         Begin VB.Label Label15 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Cant."
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   4680
            TabIndex        =   46
            Top             =   120
            Width           =   375
         End
         Begin VB.Label Label16 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Precio Unitario"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   5520
            TabIndex        =   45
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
         Left            =   5400
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   14
         Text            =   "0.00"
         Top             =   3480
         Width           =   1545
      End
      Begin VB.CommandButton Command2 
         Appearance      =   0  'Flat
         Caption         =   "&Agregar"
         Height          =   375
         Left            =   120
         TabIndex        =   12
         Top             =   3480
         Width           =   975
      End
      Begin VB.CommandButton Command3 
         Appearance      =   0  'Flat
         Caption         =   "&Eliminar"
         Height          =   375
         Left            =   1200
         TabIndex        =   13
         Top             =   3480
         Width           =   975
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
         Left            =   4320
         TabIndex        =   43
         Top             =   3480
         Width           =   975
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
         TabIndex        =   42
         Top             =   4040
         Width           =   720
      End
      Begin VB.Label Label12 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "< Doble click para eliminar ítem >"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   120
         TabIndex        =   41
         Top             =   240
         Width           =   2355
      End
   End
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   5055
      Index           =   0
      Left            =   480
      TabIndex        =   23
      Top             =   720
      Width           =   6975
      Begin VB.OptionButton Option3 
         Caption         =   "TOTALMANTE ENTREGADA"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   5040
         TabIndex        =   51
         Top             =   4400
         Width           =   1695
      End
      Begin VB.OptionButton Option2 
         Caption         =   "ENTREGADA PARCIALMENTE"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   3060
         TabIndex        =   50
         Top             =   4400
         Width           =   1815
      End
      Begin VB.OptionButton Option1 
         Caption         =   "PENDIENTE"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1440
         TabIndex        =   49
         Top             =   4440
         Width           =   1695
      End
      Begin VB.Frame Frame3 
         Caption         =   "  Datos del Cliente  "
         Height          =   2295
         Left            =   120
         TabIndex        =   32
         Top             =   840
         Width           =   6615
         Begin VB.TextBox Text3 
            Height          =   285
            Left            =   1080
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   5
            Text            =   "Text3"
            Top             =   1680
            Width           =   2655
         End
         Begin VB.TextBox Text6 
            Height          =   285
            Left            =   4440
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   6
            Text            =   "Text6"
            Top             =   1680
            Width           =   1935
         End
         Begin VB.TextBox Text2 
            Height          =   285
            Left            =   1080
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   2
            Text            =   "Text2"
            Top             =   960
            Width           =   5295
         End
         Begin VB.TextBox Text4 
            Height          =   285
            Left            =   1080
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   3
            Text            =   "Text4"
            Top             =   1320
            Width           =   2655
         End
         Begin VB.TextBox Text5 
            Height          =   285
            Left            =   4440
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
            Left            =   1080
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
            Left            =   240
            TabIndex        =   39
            Top             =   640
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
            Left            =   240
            TabIndex        =   38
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
            Left            =   3960
            TabIndex        =   37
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
            Left            =   240
            TabIndex        =   36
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
            Left            =   240
            TabIndex        =   35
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
            Left            =   3960
            TabIndex        =   34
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
            Left            =   240
            TabIndex        =   33
            Top             =   440
            Width           =   465
         End
      End
      Begin VB.ComboBox Combo2 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1440
         Sorted          =   -1  'True
         TabIndex        =   10
         Text            =   "Combo2"
         Top             =   3840
         Width           =   4935
      End
      Begin VB.TextBox Text1 
         Height          =   285
         Left            =   1440
         MaxLength       =   50
         TabIndex        =   7
         Text            =   "0"
         ToolTipText     =   "Nro. de la OC"
         Top             =   3480
         Width           =   975
      End
      Begin VB.TextBox IntText1 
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
         Left            =   1440
         TabIndex        =   0
         Text            =   "0"
         ToolTipText     =   "Número Interno"
         Top             =   240
         Width           =   1215
      End
      Begin MSMask.MaskEdBox DateText1 
         Height          =   300
         Left            =   3240
         TabIndex        =   8
         ToolTipText     =   "Fecha de la OC"
         Top             =   3480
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
      Begin MSMask.MaskEdBox DateText2 
         Height          =   300
         Left            =   5280
         TabIndex        =   9
         ToolTipText     =   "Fecha de entrega"
         Top             =   3480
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
      Begin VB.Label Label19 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Estado"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   480
         TabIndex        =   48
         Top             =   4440
         Width           =   495
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fec. Ent."
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   4560
         TabIndex        =   31
         Top             =   3480
         Width           =   645
      End
      Begin VB.Label Label3 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Cond. Pago"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   480
         TabIndex        =   30
         Top             =   3840
         Width           =   840
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   2640
         TabIndex        =   29
         Top             =   3480
         Width           =   450
      End
      Begin VB.Label Label21 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Número OC"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   480
         TabIndex        =   28
         Top             =   3480
         Width           =   825
      End
      Begin VB.Label Label14 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "< 0 = Nueva OC >"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3000
         TabIndex        =   26
         Top             =   240
         Width           =   1290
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
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   480
         TabIndex        =   25
         Top             =   240
         Width           =   870
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "- NUEVA ORDEN -"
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
         Left            =   4440
         TabIndex        =   24
         Top             =   240
         Visible         =   0   'False
         Width           =   1800
      End
   End
   Begin VB.Frame Frame4 
      Height          =   855
      Left            =   240
      TabIndex        =   27
      Top             =   6000
      Width           =   7455
      Begin VB.CommandButton Command3D4 
         Appearance      =   0  'Flat
         Caption         =   "C&onsultar"
         Height          =   495
         Left            =   5760
         TabIndex        =   21
         Top             =   240
         Width           =   1290
      End
      Begin VB.CommandButton Command3D1 
         Appearance      =   0  'Flat
         Caption         =   "&Grabar OC"
         Height          =   495
         Left            =   360
         TabIndex        =   18
         ToolTipText     =   "Guarda los cambios efectuados"
         Top             =   240
         Width           =   1290
      End
      Begin VB.CommandButton Command3D2 
         Appearance      =   0  'Flat
         Cancel          =   -1  'True
         Caption         =   "&Cancelar"
         Height          =   495
         Left            =   1800
         TabIndex        =   19
         ToolTipText     =   "Cancela las modificaciones"
         Top             =   240
         Width           =   1290
      End
      Begin VB.CommandButton Command3D3 
         Appearance      =   0  'Flat
         Caption         =   "&Borrar OC"
         Height          =   495
         Left            =   3240
         TabIndex        =   20
         ToolTipText     =   "Elimina el registro actual"
         Top             =   240
         Width           =   1290
      End
   End
   Begin ComctlLib.TabStrip TabStrip1 
      Height          =   5655
      Left            =   240
      TabIndex        =   22
      Top             =   240
      Width           =   7455
      _ExtentX        =   13150
      _ExtentY        =   9975
      _Version        =   327682
      BeginProperty Tabs {0713E432-850A-101B-AFC0-4210102A8DA7} 
         NumTabs         =   2
         BeginProperty Tab1 {0713F341-850A-101B-AFC0-4210102A8DA7} 
            Caption         =   "Datos de la OC"
            Object.Tag             =   ""
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {0713F341-850A-101B-AFC0-4210102A8DA7} 
            Caption         =   "Artículos solicitados"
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
Attribute VB_Name = "OrdenC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Op As String
Dim CurFrame As Integer
Dim Fila As Long
Dim OC As Recordset
Dim Items As Recordset
Dim Clte As Recordset
Dim FPago As Recordset
Dim TIva As Recordset
Dim Artic As Recordset
Dim Contador As Recordset
Private Sub AgregoItem()
    Call ApagoCampos
    Call PrendoBotones
    If mFils < 0 Then mFils = 0
    mFils = mFils + 1
    ReDim Preserve Matriz(mCols, mFils)
    '--------------------
    Matriz(0, mFils - 1) = Combo3.Text
    Matriz(1, mFils - 1) = Combo3.Tag
    Matriz(2, mFils - 1) = Text7
    Matriz(3, mFils - 1) = Format(Val(Text9), "Fixed")
    Matriz(4, mFils - 1) = Format(Val(Text7) * Val(Text9), "Fixed")
    Matriz(5, mFils - 1) = mFils - 1
    Matriz(6, mFils - 1) = 0
    Text8 = Format(Val(Text8) + Val(Matriz(4, mFils - 1)), "Fixed")
    '--------------------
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
    Command3.Enabled = False
    Command1.Enabled = False
    Option1.Value = True
    Option2.Value = False
    Option3.Value = False
    '-----------------------------------------------------
    Combo1.SetFocus '<<<
End Sub

Private Sub DatosClte()
    Clte.Index = "Codigo"
    Clte.Seek "=", Combo1.Tag
    If Not Clte.NoMatch Then
        If Clte("Direccion") <> "" Then Text2 = Clte("Direccion")
        If Clte("Telefono") <> "" Then Text4 = Clte("Telefono")
        If Clte("Fax") <> "" Then Text5 = Clte("Fax")
        Call Traigo(Me, TIva, "Codigo", Clte("Iva"), "Descripcion", Text3)
        If Clte("Cuit") <> "" Then Text6 = Clte("Cuit")
    End If
End Sub

Private Sub EditoItem()
    Call ApagoCampos
    Call PrendoBotones
    Fila = Val(Text12)
    '--------------------
    Matriz(0, Fila) = Combo3.Text
    Matriz(1, Fila) = Combo3.Tag
    Matriz(2, Fila) = Text7
    Matriz(3, Fila) = Format(Val(Text9), "Fixed")
    Matriz(4, Fila) = Format(Val(Text7) * Val(Text9), "Fixed")
    Text8 = Format(Val(Text8) + Val(Matriz(4, Fila)), "Fixed")
    '--------------------
    DBGrid1.Refresh
    DBGrid1.Enabled = True
    Frame5.Visible = False
End Sub

Private Sub Grabo()
    On Error GoTo ErrorHandler
    DB.BeginTrans
    If IntText1.Text = 0 Then
        'Contador------------------------
        Contador.MoveFirst
        x = Contador("Ultimo")
        x = x + 1
        Contador.Edit
        Contador("Ultimo") = x
        Contador.Update
        IntText1.Text = x
        '--------------------------------
        OC.AddNew
        OC("Nro-Int") = IntText1   '<<<
        OC("Estado") = "P"
    Else
        OC.Index = "Nro-Int"    '<<<
        OC.Seek "=", Trim(IntText1)     '<<<
        OC.Edit '<<<
    End If
    'Campos <<< --------------------------
    If IsDate(DateText1) Then
        OC("Fecha") = DateText1
    Else
        OC("Fecha") = Null
    End If
    If IsDate(DateText2) Then
        OC("Fec-Ent") = DateText2
    Else
        OC("Fec-Ent") = Null
    End If
    OC("Numero") = Trim(Text1)
    OC("Cliente") = Trim(Combo1.Tag)
    OC("Forma-Pago") = Trim(Combo2.Tag)
    OC("Imp-Total") = Val(Text8)
    'OC("Estado") = "P"
    OC.Update  '<<<
    '---------------------------------------------
    'Ítems
    If Label1.Visible = False Then
        DB.Execute "Delete * from [OC ITEMS] where [NRO-OC]= " & IntText1
    End If
    For i = 0 To mFils - 1
        Items.AddNew
        Items("Nro-OC") = IntText1
        Items("Articulo") = Matriz(1, i)
        Items("Cantidad") = Val(Matriz(2, i))
        Items("Imp-Unit") = Val(Matriz(3, i))
        Items("Imp-Total") = Val(Matriz(4, i))
        Items("Cant-Ent") = Val(Matriz(6, i))
        Items.Update
    Next i
    
    DB.CommitTrans
    MsgBox "Orden de Compra Nº: " & IntText1, 64
    Call Command3D2_Click
    Exit Sub

ErrorHandler:
    MsgBox "Operación Anulada", 16
    DB.Rollback
    Call Command3D2_Click
    Exit Sub
End Sub

Private Sub Limpio()
    Op = ""
    Label1.Visible = False
    IntText1.Locked = False: IntText1.Text = 0
    Text1 = ""
    Text2 = ""
    Text3 = ""
    Text4 = ""
    Text5 = ""
    Text6 = ""
    Text12 = ""
    Combo1.Clear
    Combo1.Text = ""
    Combo1.Tag = ""
    Combo2.Text = ""
    Combo2.Tag = ""
    Call BorroFechaL(DateText1)
    Call BorroFechaL(DateText2)
    Option1.Value = False
    Option2.Value = False
    Option3.Value = False
    '-------------------------------
    Command3D1.Enabled = False
    Command3D2.Enabled = False
    Command3D3.Enabled = False
    Command3D4.Enabled = True
    '-------------------------------
    Text7 = ""
    Text8 = "0.00"
    Text9 = ""
    Text10 = ""
    Combo3.Clear
    Combo3.Tag = ""
    Combo3.Text = ""
    Label17.Caption = ""
    Call ApagoCampos
    Command2.Enabled = False
    Command3.Enabled = False
    Command1.Enabled = False
    mFils = -1
    mCols = 7
    Erase Matriz
    DBGrid1.Enabled = False
    DBGrid1.Refresh
    CurFrame = 1
    TabStrip1.Tabs(1).Selected = True
    'TabStrip1.SelectedItem = "Datos de la OC"
    Frame1(0).Visible = True
    Frame1(1).Visible = False
    Frame5.Visible = False
End Sub


Private Sub TraigoDatos()
    Command3D1.Enabled = True
    Command3D2.Enabled = True
    Command3D3.Enabled = True
    Command3D4.Enabled = False
    '-------------------------------------------------------
    'Campos <<<
    IntText1 = OC("Nro-Int")
    Call Traigo(Me, Clte, "Codigo", OC("Cliente"), "Razon-Social", Combo1)
    Call DatosClte
    If OC("Numero") <> "" Then Text1.Text = Trim(OC("Numero"))
    If IsDate(OC("Fecha")) Then DateText1.Text = Format(OC("Fecha"), "dd/mm/yyyy")
    If IsDate(OC("Fec-Ent")) Then DateText2.Text = Format(OC("Fec-Ent"), "dd/mm/yyyy")
    Call Traigo(Me, FPago, "Codigo", OC("Forma-Pago"), "Descripcion", Combo2)
    If OC("Imp-Total") <> "" Then Text8 = Format(OC("Imp-Total"), "Fixed")
    Select Case OC("Estado")
        Case "P"
            Option1.Value = True
            Option2.Value = False
            Option3.Value = False
        Case "EP"
            Option1.Value = False
            Option2.Value = True
            Option3.Value = False
        Case "ET"
            Option1.Value = False
            Option2.Value = False
            Option3.Value = True
    End Select
End Sub

Private Sub ValidoDatos()
'    If Option1.Value = False Then
'        EncontroVal = 1
'        MsgBox "La orden tiene artículos entregados. No puede modificarse", vbCritical
'        Exit Sub
'    End If
    If mFils <= 0 Then
        EncontroVal = 1
        MsgBox "No hay artículos cargados", vbExclamation
        Exit Sub
    End If
    Call Valido(Me, Clte, "Razon-Social", Combo1.Text, "Codigo", Combo1)
    If EncontroVal = 1 Then
        Combo1.Text = ""
        Combo1.Tag = ""
        Combo1.SetFocus
        Exit Sub
    End If
    If Text1 = "" Then
        EncontroVal = 1
        Text1.SetFocus
        Exit Sub
    End If
    If Not IsDate(DateText1) Then
        Call BorroFechaL(DateText1)
        EncontroVal = 1
        DateText1.SetFocus
        Exit Sub
    End If
    If Not IsDate(DateText2) Then
        Call BorroFechaL(DateText2)
        EncontroVal = 1
        DateText2.SetFocus
        Exit Sub
    End If
    Call Valido(Me, FPago, "Descripcion", Combo2.Text, "Codigo", Combo2)
    If EncontroVal = 1 Then
        Combo2.Text = ""
        Combo2.Tag = ""
        Combo2.SetFocus
        Exit Sub
    End If
End Sub
Private Sub ValidoItem()
    Call Valido(Me, Artic, "Identificacion", Combo3.Text, "Codigo", Combo3)
    If EncontroVal = 1 Then
        Combo3.Text = ""
        Combo3.Tag = ""
        Combo3.SetFocus
        Exit Sub
    End If
    For i = 0 To mFils - 1
        If Val(Matriz(1, i)) = Val(Combo3.Tag) And Val(Matriz(5, i)) <> Val(Text12) Then
            EncontroVal = 1
            MsgBox "Artículo repetido", vbCritical
            Command2.Enabled = True
            Exit Sub
        End If
    Next i
    If Val(Text7) = 0 Then
        EncontroVal = 1
        Text7.SetFocus
        Exit Sub
    End If
    If Val(Text7) < Val(Text10) Then
        EncontroVal = 1
        Text7.SetFocus
        Exit Sub
    End If
    If Val(Text9) = 0 Then
        EncontroVal = 1
        Exit Sub
    End If
End Sub

Private Sub Verifico()
    If Option1.Value = False Then
        EncontroVal = 1
        MsgBox "La orden tiene artículos entregados. No puede modificarse", vbCritical
        Exit Sub
    End If
End Sub

Private Sub Combo1_GotFocus()
    Call Foco(Combo1)
End Sub


Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BCombo(Me, Combo1, "Clientes", "Razon-Social", "Codigo", 2, "", Clte) '<<<
        If Combo1.Tag <> "" Then
            Call DatosClte
            Text1.SetFocus
        End If
    End If
End Sub


Private Sub Combo2_GotFocus()
    Call Foco(Combo2)
End Sub


Private Sub Combo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BCombo(Me, Combo2, "Formas de Pago", "DESCRIPCION", "CODIGO", 2, "", FPago) '<<<
        If Combo2.Tag <> "" Then
            TabStrip1.Tabs(2).Selected = True
        End If
    End If
End Sub


Private Sub Combo3_GotFocus()
    Call Foco(Combo3)
End Sub


Private Sub Combo3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BCombo(Me, Combo3, "Articulos", "IDENTIFICACION", "CODIGO", 2, "", Artic) '<<<
        If Combo3.Tag <> "" Then Text7.SetFocus
    End If
End Sub


Private Sub Command1_Click()
    Op = "M"
    Text12 = ""
    Frame5.Visible = True
    Text12.SetFocus
End Sub

Private Sub Command2_Click()
    Call PrendoCampos
    Call ApagoBotones
    Label17.Caption = "Agregando ..."
    Op = "A"
    Combo3.SetFocus
End Sub

Private Sub Command3_Click()
'    If DBGrid1.Row >= 0 Then
'        res = MsgBox("¿Confirma el borrado del artículo " & DBGrid1.Columns(0).Value & " ?", 36)
'        If res = 6 Then
'            Text8 = Format(Val(Text8) - Val(DBGrid1.Columns(4).Value), "Fixed")
'            Call BorroFilaM(DBGrid1, ByVal Fila, Matriz, mFils, mCols)
'            Call Renumero
'            DBGrid1.Refresh
'        End If
'        Command3.Enabled = False
'        If Command2.Enabled = True Then Command2.SetFocus
'    End If
    Op = "B"
    Text12 = ""
    Frame5.Visible = True
    Text12.SetFocus
End Sub


Private Sub Command3D1_Click()
    EncontroVal = 0
    Call ValidoDatos
    If EncontroVal = 0 Then Call Grabo
End Sub


Private Sub Command3D2_Click()
    Call Limpio
    IntText1.SetFocus
End Sub

Private Sub Command3D3_Click()
    EncontroVal = 0
    Call Verifico
    If EncontroVal = 0 Then
        res = MsgBox("¿ Confirma borrar la Orden ?", 36)
        If res = 6 Then
            On Error GoTo ErrorHandlerb
            DB.BeginTrans
            DB.Execute "Delete * from [ORDENES COMPRA] where [NRO-INT] = " & IntText1
            DB.Execute "Delete * from [OC ITEMS] where [NRO-OC] = " & IntText1
            DB.CommitTrans
            Call Command3D2_Click
        Else
            Exit Sub
        End If
    Else
        MsgBox "No puede eliminarse", 16
    End If
    Exit Sub
    
ErrorHandlerb:
    MsgBox "Operación Anulada", 16
    DB.Rollback
    Call Command3D2_Click
    Exit Sub
End Sub


Private Sub Command3D4_Click()
    gOC = 0
    BusqOC.Show 1
    If gOC > 0 Then
        IntText1 = gOC
        Call IntText1_KeyPress(13)
    End If
End Sub


Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText1 <> "" Then
            If IsDate(DateText1) Then
                DateText2.SetFocus
            Else
                Call BorroFechaL(DateText1)
            End If
        End If
    End If
End Sub


Private Sub DateText2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText2 <> "" Then
            If IsDate(DateText2) Then
                Combo2.SetFocus
            Else
                Call BorroFechaL(DateText2)
            End If
        End If
    End If
End Sub


Private Sub DBGrid1_DblClick()
'    If DBGrid1.Row >= 0 Then
'        Fila = DBGrid1.Columns(5).Value
'        Command3.Enabled = True
'        Command3.SetFocus
'    End If
End Sub


Private Sub DBGrid1_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    Call LeoDatos(ByVal RowBuf, StartLocation, ByVal ReadPriorRows)
End Sub


Private Sub Form_Load()
    Call CentraForm(Me)
    Set Clte = DB.OpenRecordset("Clientes")
    Set FPago = DB.OpenRecordset("Formas de Pago")
    Set TIva = DB.OpenRecordset("Iva")
    Set OC = DB.OpenRecordset("Ordenes Compra")
    Set Items = DB.OpenRecordset("OC Items")
    Set Artic = DB.OpenRecordset("Articulos")
    Set Contador = DB.OpenRecordset("Contador OC")
    Call Limpio
    Call Lleno(FPago, Combo2, "Descripcion")
End Sub
Private Sub Renumero()
    For i = 0 To mFils - 1
        Matriz(5, i) = i
    Next i
End Sub


Private Sub ApagoBotones()
    Command2.Enabled = False
    Command3.Enabled = False
    Command1.Enabled = False
End Sub


Private Sub PrendoCampos()
    Text7.Enabled = True
    Text9.Enabled = True
    Combo3.Enabled = True
End Sub


Private Sub ApagoCampos()
    Text7.Enabled = False
    Text9.Enabled = False
    Combo3.Enabled = False
End Sub


Sub LlenoGrid()
    Screen.MousePointer = 11
    mCols = 7
    mFils = -1
    Erase Matriz
    Set Snp = Nothing
    xCons = "Items de la OC"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Nro = IntText1
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils = Snp.RecordCount
        ReDim Matriz(mCols, mFils)
        For i = 0 To mFils - 1
            Matriz(0, i) = Snp("Identificacion")
            Matriz(1, i) = Snp("Articulo")
            Matriz(2, i) = Snp("Cantidad")
            Matriz(3, i) = Format(Snp("Imp-Unit"), "Fixed")
            Matriz(4, i) = Format(Snp("Imp-Total"), "Fixed")
            Matriz(5, i) = i
            Matriz(6, i) = Snp("Cant-Ent")
            If i < mFils - 1 Then Snp.MoveNext
        Next i
    End If
    DBGrid1.Enabled = True
    DBGrid1.Refresh
    Screen.MousePointer = 0
End Sub

Private Sub IntText1_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub IntText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(IntText1) Then
            OC.Index = "Nro-Int"
            OC.Seek "=", IntText1
            If OC.NoMatch Then
                IntText1.Text = 0
                IntText1.Locked = True
                Call Alta
                Exit Sub
            Else
                IntText1.Locked = True
                Label1.Visible = False
                Call TraigoDatos
                Call LlenoGrid
                Command2.Enabled = True
                Command3.Enabled = True
                Command1.Enabled = True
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


Private Sub PrendoBotones()
    Command2.Enabled = True
    Command3.Enabled = True     'antes no
    Command1.Enabled = True
End Sub


Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Val(Text1) <> 0 Then
            DateText1.SetFocus
        End If
    End If
End Sub


Private Sub Text12_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Not IsNumeric(Text12) Then
            Text12 = ""
            Frame5.Visible = False
            Exit Sub
        End If
        x = Val(Text12)       'X = #
        fff = -1
        For k = 0 To mFils - 1
            If Val(Matriz(5, k)) = x Then
                fff = k
                Impor = Val(Matriz(4, k))
                Exit For
            End If
        Next k
        If fff >= 0 Then
            If Op = "B" Then
                If Val(Matriz(6, fff)) > 0 Then
                    MsgBox "Este artículo ha sido entregado. No puede borrarse", vbCritical
                Else
                    r = MsgBox("¿Confirma la eliminación del ítem " & Matriz(0, fff) & "?", 36)
                    If r = 6 Then
                        Text8 = Format(Val(Text8) - Impor, "Fixed")
                        Call BorroFilaM(DBGrid1, ByVal fff, Matriz, mFils, mCols)
                        Call Renumero
                    End If
                End If
                Text12 = ""
                Op = ""
                Call ApagoCampos
                Call PrendoBotones
                Frame5.Visible = False
                DBGrid1.Refresh
                If Command2.Enabled = True Then Command2.SetFocus
            Else
                Text8 = Format(Val(Text8) - Impor, "Fixed")
                Combo3.Text = Matriz(0, fff)
                Combo3.Tag = Matriz(1, fff)
                Text7 = Matriz(2, fff)
                Text9 = Format(Val(Matriz(3, fff)), "Fixed")
                Text10 = Matriz(6, fff)
                Call PrendoCampos
                Call ApagoBotones
                Combo3.SetFocus
            End If
        End If
        'Call LimpioVal
    End If
End Sub


Private Sub Text7_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text7) Then
            If Val(Text7) > 0 Then
                If Val(Text7) < Val(Text10) Then
                    Text7 = Text10
                Else
                    Text9.SetFocus
                End If
            End If
        Else
            Text7 = ""
        End If
    End If
End Sub


Private Sub Text9_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text9) Then
            If Val(Text9) > 0 Then
                EncontroVal = 0
                Call ValidoItem
                If EncontroVal = 0 Then
                    If Op = "A" Then
                        Call AgregoItem
                    Else
                        Call EditoItem
                    End If
                Else
                    Call ApagoCampos
                    Call PrendoBotones
                End If
                Combo3.Clear
                Combo3.Text = ""
                Combo3.Tag = ""
                Text7 = ""
                Text9 = ""
                Text10 = ""
                If Command2.Enabled = True Then Command2.SetFocus
            End If
        Else
            Text9 = ""
        End If
    End If
End Sub


