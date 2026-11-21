VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form MovStock 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5745
   ClientLeft      =   2130
   ClientTop       =   2055
   ClientWidth     =   6690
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
   Icon            =   "MovStock.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5745
   ScaleWidth      =   6690
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command3D2 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   3360
      Picture         =   "MovStock.frx":0A02
      Style           =   1  'Graphical
      TabIndex        =   22
      ToolTipText     =   "Cancelar las modificaciones"
      Top             =   5040
      Width           =   810
   End
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   2520
      Picture         =   "MovStock.frx":0D0C
      Style           =   1  'Graphical
      TabIndex        =   21
      ToolTipText     =   "Guardar los cambios"
      Top             =   5040
      Width           =   810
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
      Height          =   285
      Left            =   5160
      MaxLength       =   20
      TabIndex        =   4
      Text            =   "Text3"
      Top             =   1920
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Caption         =   "[ Datos del movimiento ]"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2295
      Left            =   240
      TabIndex        =   15
      Top             =   2520
      Width           =   6135
      Begin VB.TextBox Text5 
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
         Height          =   285
         Left            =   3480
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   10
         Text            =   "Text5"
         Top             =   1560
         Width           =   1935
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
         Left            =   720
         Sorted          =   -1  'True
         TabIndex        =   9
         Text            =   "Combo3"
         Top             =   1560
         Width           =   2535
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
         Left            =   1440
         Sorted          =   -1  'True
         TabIndex        =   8
         Text            =   "Combo2"
         Top             =   840
         Width           =   3975
      End
      Begin VB.OptionButton Option2 
         Caption         =   "&Egreso"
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
         Height          =   255
         Left            =   1560
         TabIndex        =   6
         Top             =   360
         Width           =   1215
      End
      Begin VB.OptionButton Option1 
         Caption         =   "&Ingreso"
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
         Height          =   255
         Left            =   480
         TabIndex        =   5
         Top             =   360
         Width           =   1215
      End
      Begin MSMask.MaskEdBox DateText1 
         Height          =   300
         Left            =   4320
         TabIndex        =   7
         Top             =   360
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
      Begin VB.Label Label9 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Precio costo"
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
         Left            =   3480
         TabIndex        =   20
         Top             =   1320
         Width           =   885
      End
      Begin VB.Label Label8 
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
         Left            =   720
         TabIndex        =   19
         Top             =   1320
         Width           =   420
      End
      Begin VB.Label Label7 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Motivo"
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
         TabIndex        =   18
         Top             =   840
         Width           =   480
      End
      Begin VB.Label Label6 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha mov."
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
         TabIndex        =   17
         Top             =   360
         Width           =   840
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
      Left            =   1320
      Locked          =   -1  'True
      MaxLength       =   20
      TabIndex        =   3
      Text            =   "Text4"
      Top             =   1920
      Width           =   3015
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
      Left            =   1320
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   2
      Text            =   "Text2"
      Top             =   1560
      Width           =   5055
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
      Left            =   1320
      Locked          =   -1  'True
      MaxLength       =   100
      TabIndex        =   1
      Text            =   "Text1"
      Top             =   1200
      Width           =   5055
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
      Width           =   5055
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   0
      Top             =   0
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
      WindowShowRefreshBtn=   -1  'True
   End
   Begin VB.Label Label5 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Cantidad"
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
      Left            =   4440
      TabIndex        =   16
      Top             =   1920
      Width           =   630
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo Artículo"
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
      TabIndex        =   14
      Top             =   1920
      Width           =   915
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Descripcion"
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
      TabIndex        =   13
      Top             =   1560
      Width           =   840
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00800000&
      X1              =   6360
      X2              =   240
      Y1              =   840
      Y2              =   840
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Identificación"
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
      TabIndex        =   12
      Top             =   1200
      Width           =   945
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Artículo"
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
      Left            =   600
      TabIndex        =   11
      Top             =   240
      Width           =   555
   End
End
Attribute VB_Name = "MovStock"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Artic As Recordset
Dim TipA As Recordset
Dim tMot As Recordset
Dim Sto As Recordset
Dim HiSto As Recordset
Dim MovA As Recordset
Dim StoA As Recordset
Dim AjSto As Recordset
Dim Turn As Recordset
Dim LCos As Recordset
Dim LCosIt As Recordset

Dim Permiso As String

Private Sub Validar()
    Valido Me, Artic, "Identificacion", Combo1.Text, "Codigo", Combo1
    If EncontroVal = 1 Then
        Combo1.Text = ""
        Combo1.Tag = ""
        Combo1.SetFocus
        Exit Sub
    End If
    
    If Text3.Text = "" Then
        EncontroVal = 1
        Text3.SetFocus
        Exit Sub
    Else
        If Not IsNumeric(Text3.Text) Then
            Text3.Text = ""
            EncontroVal = 1
            Text3.SetFocus
            Exit Sub
        Else
            If Text3.Text <= 0 Then
                Text3.Text = ""
                EncontroVal = 1
                Text3.SetFocus
                Exit Sub
            End If
        End If
    End If

    If Option1.Value = False And Option2.Value = False Then Exit Sub
    
    If Not IsDate(DateText1.Text) Then
        EncontroVal = 1
        BorroFechaL DateText1
        DateText1.SetFocus
        Exit Sub
    End If

    Valido Me, tMot, "Descripcion", Combo2.Text, "IdMotivo", Combo2
    If EncontroVal = 1 Then
        Combo2.Text = ""
        Combo2.Tag = ""
        Combo2.SetFocus
        Exit Sub
    End If
End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo1.Text = "" Then Exit Sub
        BCombo Me, Combo1, "Articulos", "Identificacion", "CODIGO", 2, "", Artic
        If Combo1.Tag <> "" Then
            TraerDatos
            Text3.SetFocus
        End If
    End If
End Sub











Private Sub Combo2_GotFocus()
    Foco Combo2
End Sub


Private Sub Combo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Fil = "Visible='S' and IdMotivo <> 'D'"
        BCombo Me, Combo2, "Motivos_Stock", "Descripcion", "IdMotivo", 2, Format$(Fil), tMot
        If Combo2.Tag <> "" Then
            If tMot("Sentido") <> "" Then
                If tMot("Sentido") = "E" Then
                    Option1.Value = True
                Else
                    Option2.Value = True
                End If
            End If
            If Combo2.Tag = "B" Then    'Baja por rotura
                Combo3.Enabled = True
                Combo3.SetFocus
            Else
                Combo3.Enabled = False
                Combo3.ListIndex = -1
                Combo3.Tag = 0
                If Command3D1.Enabled = True Then Command3D1.SetFocus
            End If
        End If
    End If
End Sub


Private Sub Combo3_GotFocus()
    Foco Combo3
End Sub


Private Sub Combo3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo3, "Turnos", "Descripcion", "Codigo", 2, "", Turn
        If Combo3.Tag <> "" Then
            If Command3D1.Enabled = True Then Command3D1.SetFocus
        End If
    End If
End Sub


Private Sub Command3D1_Click()
    If InStr(Permiso, "M") = 0 Then
        MsgBox "No tiene autorización para Modificar", vbCritical
        Exit Sub
    End If
    
    EncontroVal = 0
    Validar

    If EncontroVal = 0 Then
        If Option1.Value = True Then
            res = MsgBox("¿Confirma el ingreso?", 36)
        End If
        If Option2.Value = True Then
            res = MsgBox("¿Confirma el egreso?", 36)
        End If
        If res = 6 Then Grabar
    End If
End Sub

Private Sub Command3D2_Click()
    Limpiar
    Combo1.SetFocus
End Sub

Private Sub TraerDatos()
    Combo1.Enabled = False
    Command3D1.Enabled = True
    Command3D2.Enabled = True
    '-------------------------------------------------------
    'Campos <<<
    Artic.Index = "Codigo"
    Artic.Seek "=", Combo1.Tag
    If Not Artic.NoMatch Then
        If Artic("Identificacion") <> "" Then Text1.Text = Artic("Identificacion")
        If Artic("Descripcion") <> "" Then Text2.Text = Artic("Descripcion")
        Traigo Me, TipA, "IdTipo_Articulo", Artic("IdTipo_Articulo"), "Descripcion", Text4
    End If
    'Costo
    Lista = 0
    Text5.Text = ""
    LCos.Seek "=", "S"
    If Not LCos.NoMatch Then Lista = LCos("Codigo")
    
    LCosIt.Seek "=", Lista, Combo1.Tag
    If Not LCosIt.NoMatch Then Text5.Text = Format(LCosIt("Costo"), "Fixed")
End Sub


Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateText1) Then
            Combo2.SetFocus
        Else
            BorroFechaL DateText1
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
    Me.Caption = "Movimientos de Stock de Artículos"
    Set Artic = DB.OpenRecordset("Articulos")  '<<<
    Set tMot = DB.OpenRecordset("Motivos_Stock")
    Set TipA = DB.OpenRecordset("Articulos_Tipos")
    Set Turn = DB.OpenRecordset("Turnos")
    
    Set Sto = DB.OpenRecordset("STOCKS")
        Sto.Index = "Articulo"
    Set HiSto = DB.OpenRecordset("STOCK HISTORICO")
        HiSto.Index = "Fecha+Art"
        
    Set MovA = DB.OpenRecordset("Stock_Art_Mov")
    Set StoA = DB.OpenRecordset("Stock_Art")
        StoA.Index = "Articulo"
        
    Set LCos = DB.OpenRecordset("Costos")
        LCos.Index = "Activa"
    Set LCosIt = DB.OpenRecordset("Costos Items")
        LCosIt.Index = "Lista+Art"
        
    Set AjSto = DB.OpenRecordset("STOCK AJUSTES")
    
    Limpiar
    LlenoF "Motivos_Stock", Combo2, "Descripcion", "Visible = 'S' and IdMotivo <> 'D'"
    Lleno Turn, Combo3, "Descripcion"
    
    Permiso = qPermisos(ByVal gbNivel, "PRO04") 'Igual que Stocks
End Sub

Private Sub Grabar()
    On Error GoTo ErrorHandler
    DBEngine.BeginTrans
    
    If Option1.Value = True Then CantMov = Val(Text3.Text)
    If Option2.Value = True Then CantMov = Val(Text3.Text) * (-1)
    
    'Esto lo pongo x compatibilidad hacia atrás, pero
    'en realidad lo que importa es lo que hago en
    'Stock_Art y Stock_Art_Mov
    Sto.Seek "=", Combo1.Tag
    If Sto.NoMatch Then
        Sto.AddNew
        Sto("Articulo") = Combo1.Tag
        Sto("Stock-Ini") = IIf(CantMov < 0, 0, CantMov)
        Sto("Stock-Act") = IIf(CantMov < 0, 0, CantMov)
        Sto.Update
        Hay = Sto("Stock-Act")
    Else
        Sto.Edit
        Sto("Stock-Act") = Sto("Stock-Act") + CantMov
        Sto.Update
        Hay = Sto("Stock-Act")
    End If
        
    'Actualizo stock histórico
    HiSto.Seek "=", DateText1, Combo1.Tag
    If HiSto.NoMatch Then
        HiSto.AddNew
        HiSto("Fecha") = DateText1
        HiSto("Articulo") = Combo1.Tag
        HiSto("Lista") = gListaC
    Else
        HiSto.Edit
    End If
    HiSto("Stock") = Hay
    HiSto.Update
    '-----------------------------------------
    'Aplico el ajuste
    If CantMov <> 0 Then
        With AjSto
            .AddNew
            !fecha = DateText1
            !Articulo = Combo1.Tag
            !Lista = gListaC
            !Ajuste = CantMov
            .Update
        End With
        '25/11/04
        StoA.Seek "=", Combo1.Tag
        If StoA.NoMatch Then
            StoA.AddNew
            StoA("Articulo") = Combo1.Tag
            StoA("Cantidad") = IIf(CantMov < 0, 0, CantMov)
            StoA("Fecha") = DateText1
            StoA.Update
        Else
            StoA.Edit
            StoA("Cantidad") = StoA("Cantidad") + CantMov
            If DateValue(DateText1) > DateValue(StoA("Fecha")) Then StoA("Fecha") = DateText1
            StoA.Update
        End If
        
        If Text5.Text = "" Then Text5.Text = 0
        With MovA
            .AddNew
            !Articulo = Combo1.Tag
            !Cantidad = CantMov
            !fecha = DateText1
            !Tipo_Mov = Combo2.Tag
            !Sentido = IIf(Option1.Value = True, "E", "S")
            If Combo3.Tag <> "" Then !Turno = Combo3.Tag
            !Costo = Text5.Text
            .Update
        End With
    End If
     
    DBEngine.CommitTrans
    Command3D2_Click
    Exit Sub
    
ErrorHandler:
    MsgBox "Operación anulada", 16
    DBEngine.Rollback
    Command3D2_Click
    Exit Sub
End Sub

Private Sub Limpiar()
    Combo1.Clear: Combo1.Tag = ""
    Combo2.Text = "": Combo2.Tag = ""
    Combo3.Text = "": Combo3.Tag = ""
    Text1.Text = ""
    Text2.Text = ""
    Text4.Text = ""
    Text3.Text = ""
    Text5.Text = ""
    BorroFechaL DateText1
    Option1.Value = False
    Option2.Value = False

    Command3D1.Enabled = False
    Command3D2.Enabled = False
    Combo1.Enabled = True
End Sub



Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text1.Text = UCase(Text1.Text)
        If Text1.Text <> "" Then
            Artic.Index = "RAZON-SOCIAL"       '<<<
            Artic.Seek "=", Trim(Text1.Text)  '<<<
            If Not Artic.NoMatch Then
                If Combo1.Text = "(nuevo)" Then
                    MsgBox "Ya existe !", 48 '<<<
                Else
                    If Trim(Artic("CODIGO")) = Trim(Combo1.Tag) Then
                        Text2.SetFocus
                    Else
                        MsgBox "Ya existe !", 48 '<<<
                    End If
                End If
            Else
                Text2.SetFocus
            End If
        End If
    End If
End Sub



Private Sub Text2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text4.SetFocus
    End If
End Sub




Private Sub Text3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text3 <> "" Then
            If IsNumeric(Text3) Then
                If Text3.Text <= 0 Then
                    Text3.Text = ""
                Else
                    DateText1.SetFocus
                End If
            Else
                Text3 = ""
            End If
        End If
    End If
End Sub


Private Sub Text4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text3.SetFocus
    End If
End Sub











