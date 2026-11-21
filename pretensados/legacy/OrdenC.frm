VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "comctl32.ocx"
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
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   5240
      Index           =   1
      Left            =   360
      TabIndex        =   37
      Top             =   550
      Width           =   7215
      Begin MSDBGrid.DBGrid DBGrid1 
         Height          =   4095
         Left            =   120
         OleObjectBlob   =   "OrdenC.frx":23D2
         TabIndex        =   11
         Top             =   480
         Width           =   6975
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
         Left            =   4560
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   12
         Text            =   "0.00"
         Top             =   4800
         Width           =   1545
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "PEDIDOS TOTALIZADOS POR ARTICULO"
         ForeColor       =   &H00000080&
         Height          =   195
         Left            =   2160
         TabIndex        =   43
         Top             =   240
         Width           =   3135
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
         Left            =   3480
         TabIndex        =   38
         Top             =   4800
         Width           =   975
      End
   End
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   5055
      Index           =   0
      Left            =   480
      TabIndex        =   20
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
         TabIndex        =   42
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
         TabIndex        =   41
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
         TabIndex        =   40
         Top             =   4440
         Width           =   1695
      End
      Begin VB.Frame Frame3 
         Caption         =   "  Datos del Cliente  "
         Height          =   2295
         Left            =   120
         TabIndex        =   29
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
            TabIndex        =   36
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
            TabIndex        =   35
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
            TabIndex        =   34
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
            TabIndex        =   33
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
            TabIndex        =   32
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
            TabIndex        =   31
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
            TabIndex        =   30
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
         Left            =   5280
         TabIndex        =   9
         ToolTipText     =   "Fecha de entrega"
         Top             =   3480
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
      Begin VB.Label Label19 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Estado"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   480
         TabIndex        =   39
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
         TabIndex        =   28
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
         TabIndex        =   27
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
         TabIndex        =   26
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
         TabIndex        =   25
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
         TabIndex        =   23
         Top             =   240
         Width           =   1290
      End
      Begin VB.Label Label28 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "N° Interno"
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
         TabIndex        =   22
         Top             =   240
         Width           =   885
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
         TabIndex        =   21
         Top             =   240
         Visible         =   0   'False
         Width           =   1800
      End
   End
   Begin VB.Frame Frame4 
      Height          =   855
      Left            =   240
      TabIndex        =   24
      Top             =   6000
      Width           =   7455
      Begin VB.CommandButton Command3D4 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   6240
         Picture         =   "OrdenC.frx":35BC
         Style           =   1  'Graphical
         TabIndex        =   18
         ToolTipText     =   "Consultar"
         Top             =   240
         Width           =   810
      End
      Begin VB.CommandButton Command3D3 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   2040
         Picture         =   "OrdenC.frx":3FBE
         Style           =   1  'Graphical
         TabIndex        =   15
         ToolTipText     =   "Borrar OC"
         Top             =   240
         Width           =   810
      End
      Begin VB.CommandButton Command3D2 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   1200
         Picture         =   "OrdenC.frx":4548
         Style           =   1  'Graphical
         TabIndex        =   14
         ToolTipText     =   "Cancelar las modificaciones"
         Top             =   240
         Width           =   810
      End
      Begin VB.CommandButton Command3D1 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   360
         Picture         =   "OrdenC.frx":4852
         Style           =   1  'Graphical
         TabIndex        =   13
         ToolTipText     =   "Guardar OC"
         Top             =   240
         Width           =   810
      End
      Begin VB.CommandButton Command1 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   5400
         Picture         =   "OrdenC.frx":48D3
         Style           =   1  'Graphical
         TabIndex        =   17
         ToolTipText     =   "Ajustes"
         Top             =   240
         Width           =   810
      End
      Begin VB.CommandButton Command2 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   4560
         Picture         =   "OrdenC.frx":52D5
         Style           =   1  'Graphical
         TabIndex        =   16
         ToolTipText     =   "Items OC"
         Top             =   240
         Width           =   810
      End
   End
   Begin ComctlLib.TabStrip TabStrip1 
      Height          =   5655
      Left            =   240
      TabIndex        =   19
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
Dim op As String
Dim CurFrame As Integer
Dim Fila As Long
Dim OC As Recordset
Dim Items As Recordset
Dim Clte As Recordset
Dim FPago As Recordset
Dim TIva As Recordset
Dim Artic As Recordset
Dim Contador As Recordset
Dim Permiso As String
Private Sub Alta()
    Command3D1.Enabled = True
    Command3D2.Enabled = True
    Command3D3.Enabled = False
    Command3D4.Enabled = False
    Label1.Visible = True
    '-----------------------------------------------------
    Command2.Enabled = False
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
        Traigo Me, TIva, "Codigo", Clte("Iva"), "Descripcion", Text3
        If Clte("Cuit") <> "" Then Text6 = Clte("Cuit")
    End If
End Sub

Private Sub Grabo()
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
        
    
    On Error GoTo ErrorHandler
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
    OC("Imp-Total") = CDbl(Text8)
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
        Items("Cantidad") = CDbl(Matriz(2, i))
        Items("Imp-Unit") = CDbl(Matriz(3, i))
        Items("Imp-Total") = CDbl(Matriz(4, i))
        Items("Cant-Ent") = CDbl(Matriz(6, i))
        Items.Update
    Next i
    
    DBEngine.CommitTrans
    MsgBox "Orden de Compra Nº: " & IntText1, 64
    Command3D2_Click
    Exit Sub

ErrorHandler:
    MsgBox "Operación Anulada", 16
    DBEngine.Rollback
    Command3D2_Click
    Exit Sub
End Sub

Private Sub Limpio()
    op = ""
    Label1.Visible = False
    IntText1.Locked = False: IntText1.Text = 0
    Text1 = ""
    Text2 = ""
    Text3 = ""
    Text4 = ""
    Text5 = ""
    Text6 = ""
    Combo1.Clear
    Combo1.Text = ""
    Combo1.Tag = ""
    Combo2.Text = ""
    Combo2.Tag = ""
    BorroFechaL DateText1
    BorroFechaL DateText2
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
    Text10 = ""
    Command2.Enabled = False
    mFils = -1
    mCols = 7
    Erase Matriz
    DBGrid1.Enabled = False
    DBGrid1.Refresh
    CurFrame = 1
    TabStrip1.Tabs(1).Selected = True
    Frame1(0).Visible = True
    Frame1(1).Visible = False
End Sub


Private Sub TraigoDatos()
    Command3D1.Enabled = True
    Command3D2.Enabled = True
    Command3D3.Enabled = True
    Command3D4.Enabled = False
    '-------------------------------------------------------
    'Campos <<<
    IntText1 = OC("Nro-Int")
    Traigo Me, Clte, "Codigo", OC("Cliente"), "Razon-Social", Combo1
    DatosClte
    If OC("Numero") <> "" Then Text1.Text = Trim(OC("Numero"))
    If IsDate(OC("Fecha")) Then DateText1.Text = Format(OC("Fecha"), "dd/mm/yyyy")
    If IsDate(OC("Fec-Ent")) Then DateText2.Text = Format(OC("Fec-Ent"), "dd/mm/yyyy")
    Traigo Me, FPago, "Codigo", OC("Forma-Pago"), "Descripcion", Combo2
    If OC("Imp-Total") <> "" Then Text8.Text = ADecimal(gbSepDec, OC("Imp-Total"))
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
'    If mFils <= 0 Then
'        EncontroVal = 1
'        MsgBox "No hay artículos cargados", vbExclamation
'        Exit Sub
'    End If
    Valido Me, Clte, "Razon-Social", Combo1.Text, "Codigo", Combo1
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
        BorroFechaL DateText1
        EncontroVal = 1
        DateText1.SetFocus
        Exit Sub
    End If
    If DateText2 <> "__/__/____" Then
        If Not IsDate(DateText2) Then
            BorroFechaL DateText2
            EncontroVal = 1
            DateText2.SetFocus
            Exit Sub
        End If
    End If
    Valido Me, FPago, "Descripcion", Combo2.Text, "Codigo", Combo2
    If EncontroVal = 1 Then
        Combo2.Text = ""
        Combo2.Tag = ""
        Combo2.SetFocus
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
    Foco Combo1
End Sub


Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo1, "Clientes", "Razon-Social", "Codigo", 2, "", Clte
        If Combo1.Tag <> "" Then
            DatosClte
            Text1.SetFocus
        End If
    End If
End Sub


Private Sub Combo2_GotFocus()
    Foco Combo2
End Sub


Private Sub Combo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo2, "Formas de Pago", "DESCRIPCION", "CODIGO", 2, "", FPago
        If Combo2.Tag <> "" Then
            If Label1.Visible = True Then
                If Command3D1.Enabled = True Then Command3D1.SetFocus
            Else
                TabStrip1.Tabs(2).Selected = True
            End If
        End If
    End If
End Sub


Private Sub Command1_Click()
    MsgBox "¡Atención! Va a realizar modificaciones en Ordenes de Compra...", vbExclamation
      
    r = MsgBox("¿Confirma la operación?", vbYesNo)
    If r = 6 Then
        OCAjuste.IntText1 = IntText1
        OCAjuste.Text1 = Text1
        OCAjuste.Text2 = Combo1.Text
        OCAjuste.Text8 = Text8
        OCAjuste.Show 1
        LlenoGrid
    End If
End Sub

Private Sub Command2_Click()
    OCVtos.IntText1 = IntText1
    OCVtos.Text1 = Text1
    OCVtos.Text2 = Combo1.Text
    OCVtos.Text8 = Text8
    OCVtos.Show 1
    LlenoGrid
End Sub


Private Sub Command3D1_Click()
    EncontroVal = 0
    ValidoDatos
    If EncontroVal = 0 Then Grabo
End Sub


Private Sub Command3D2_Click()
    Limpio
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
        res = MsgBox("¿ Confirma borrar la Orden ?", 36)
        If res = 6 Then
            On Error GoTo ErrorHandlerB
            DBEngine.BeginTrans
            DB.Execute "Delete * from [ORDENES COMPRA] where [NRO-INT] = " & IntText1
            DB.Execute "Delete * from [OC ITEMS] where [NRO-OC] = " & IntText1
            DB.Execute "Delete * from [OC VTOS] where [NRO-OC] = " & IntText1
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
    BusqOC.Show 1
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
                Combo2.SetFocus
            Else
                BorroFechaL DateText2
            End If
        End If
    End If
End Sub



Private Sub DBGrid1_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    LeoDatos ByVal RowBuf, StartLocation, ByVal ReadPriorRows
End Sub


Private Sub Form_Activate()
        If InStr(Permiso, "C") = 0 Then
            MsgBox "No tiene autorización para Consultar", vbCritical
            Unload Me
        End If
End Sub

Private Sub Form_Load()
    Set Clte = DB.OpenRecordset("Clientes")
    Set FPago = DB.OpenRecordset("Formas de Pago")
    Set TIva = DB.OpenRecordset("Iva")
    Set OC = DB.OpenRecordset("Ordenes Compra")
    Set Items = DB.OpenRecordset("OC Items")
    Set Artic = DB.OpenRecordset("Articulos")
    Set Contador = DB.OpenRecordset("Contador OC")
    Limpio
    Lleno FPago, Combo2, "Descripcion"
    Permiso = qPermisos(gbNivel, "PED01")
End Sub
Private Sub Renumero()
    For i = 0 To mFils - 1
        Matriz(5, i) = i
    Next i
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
        Text8 = 0
        For i = 0 To mFils - 1
            Matriz(0, i) = Snp("Identificacion")
            Matriz(1, i) = Snp("Articulo")
            Matriz(2, i) = Snp("Cantidad")
            Matriz(3, i) = ADecimal(gbSepDec, Snp("Imp-Unit"))
            Matriz(4, i) = ADecimal(gbSepDec, Snp("Imp-Total"))
            Matriz(5, i) = i
            Matriz(6, i) = Snp("Cant-Ent")
            Text8.Text = ADecimal(gbSepDec, CDbl(Text8.Text) + CDbl(Snp("Imp-Total")))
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
                Alta
                Exit Sub
            Else
                IntText1.Locked = True
                Label1.Visible = False
                TraigoDatos
                LlenoGrid
                Command2.Enabled = True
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
End Sub


Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Val(Text1.Text) <> 0 Then
            DateText1.SetFocus
        End If
    End If
End Sub


