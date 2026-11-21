VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form ObrasMO 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Obras - Ingreso de mano de obra"
   ClientHeight    =   6585
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7470
   Icon            =   "ObrasMO.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6585
   ScaleWidth      =   7470
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   3960
      Picture         =   "ObrasMO.frx":0A02
      Style           =   1  'Graphical
      TabIndex        =   31
      ToolTipText     =   "Guardar los cambios"
      Top             =   5880
      Width           =   930
   End
   Begin VB.CommandButton Command3D2 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   4920
      Picture         =   "ObrasMO.frx":0A83
      Style           =   1  'Graphical
      TabIndex        =   30
      ToolTipText     =   "Cancelar las modificaciones"
      Top             =   5880
      Width           =   930
   End
   Begin VB.TextBox Text3 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   2280
      Locked          =   -1  'True
      MaxLength       =   100
      TabIndex        =   27
      Text            =   "Text3"
      Top             =   6000
      Width           =   735
   End
   Begin VB.Frame Frame1 
      Height          =   855
      Index           =   1
      Left            =   240
      TabIndex        =   23
      Top             =   4920
      Width           =   6975
      Begin VB.TextBox Text4 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   5520
         MaxLength       =   100
         TabIndex        =   13
         Text            =   "Text4"
         Top             =   360
         Width           =   615
      End
      Begin VB.TextBox Text2 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   5040
         MaxLength       =   100
         TabIndex        =   12
         Text            =   "Text2"
         Top             =   360
         Width           =   495
      End
      Begin VB.CommandButton Command6 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   6360
         Picture         =   "ObrasMO.frx":0D8D
         Style           =   1  'Graphical
         TabIndex        =   14
         ToolTipText     =   "Cancelar"
         Top             =   260
         Width           =   375
      End
      Begin VB.CommandButton cmdElim 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   640
         Picture         =   "ObrasMO.frx":315F
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Eliminar"
         Top             =   260
         Width           =   375
      End
      Begin VB.CommandButton cmdAgr 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   240
         Picture         =   "ObrasMO.frx":5531
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "Agregar"
         Top             =   260
         Width           =   375
      End
      Begin VB.ComboBox Combo1 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1560
         Sorted          =   -1  'True
         TabIndex        =   11
         Text            =   "Combo1"
         Top             =   360
         Width           =   3495
      End
      Begin VB.TextBox Text1 
         Height          =   285
         Left            =   1200
         MaxLength       =   100
         TabIndex        =   10
         Text            =   "Text1"
         Top             =   360
         Width           =   375
      End
      Begin VB.Label Label5 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "$ Hora"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   5520
         TabIndex        =   29
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label11 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "#"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   1320
         TabIndex        =   26
         Top             =   120
         Width           =   105
      End
      Begin VB.Label Label10 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Empleado"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   1680
         TabIndex        =   25
         Top             =   120
         Width           =   705
      End
      Begin VB.Label Label9 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Horas"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   5040
         TabIndex        =   24
         Top             =   120
         Width           =   420
      End
   End
   Begin VB.CommandButton Command3D4 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   5880
      Picture         =   "ObrasMO.frx":7903
      Style           =   1  'Graphical
      TabIndex        =   15
      ToolTipText     =   "Consultar"
      Top             =   5880
      Width           =   930
   End
   Begin VB.Frame Frame1 
      Height          =   1695
      Index           =   0
      Left            =   240
      TabIndex        =   16
      Top             =   120
      Width           =   6975
      Begin VB.ComboBox Combo12 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   360
         Sorted          =   -1  'True
         TabIndex        =   0
         Text            =   "Combo12"
         Top             =   480
         Width           =   4935
      End
      Begin VB.OptionButton Option2 
         Caption         =   "FINALIZADA"
         Enabled         =   0   'False
         Height          =   255
         Left            =   3960
         TabIndex        =   5
         Top             =   1200
         Width           =   1455
      End
      Begin VB.OptionButton Option1 
         Caption         =   "INICIADA"
         Enabled         =   0   'False
         Height          =   255
         Left            =   2880
         TabIndex        =   4
         Top             =   1200
         Width           =   1215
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
         Left            =   5400
         TabIndex        =   1
         Text            =   "0"
         ToolTipText     =   "Número Interno"
         Top             =   480
         Width           =   1215
      End
      Begin MSMask.MaskEdBox DateText1 
         Height          =   300
         Left            =   360
         TabIndex        =   2
         ToolTipText     =   "Fecha de la OC"
         Top             =   1200
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Enabled         =   0   'False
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
         Left            =   1560
         TabIndex        =   3
         ToolTipText     =   "Fecha de entrega"
         Top             =   1200
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Enabled         =   0   'False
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
         Left            =   5400
         TabIndex        =   6
         ToolTipText     =   "Fecha de entrega"
         Top             =   1200
         Width           =   1215
         _ExtentX        =   2143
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
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha m. obra"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   5520
         TabIndex        =   22
         Top             =   960
         Width           =   1020
      End
      Begin VB.Label Label8 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Descripción / Detalle"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   360
         TabIndex        =   21
         Top             =   240
         Width           =   1500
      End
      Begin VB.Label Label19 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Estado"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   3120
         TabIndex        =   20
         Top             =   960
         Width           =   495
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha de fin"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   1680
         TabIndex        =   19
         Top             =   960
         Width           =   885
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha de inicio"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   360
         TabIndex        =   18
         Top             =   960
         Width           =   1080
      End
      Begin VB.Label Label28 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nro. Interno"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   5520
         TabIndex        =   17
         Top             =   240
         Width           =   840
      End
   End
   Begin MSDBGrid.DBGrid DBGrid1 
      Height          =   2775
      Left            =   240
      OleObjectBlob   =   "ObrasMO.frx":8305
      TabIndex        =   7
      Top             =   2040
      Width           =   6945
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Costo hora mano de obra"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   360
      TabIndex        =   28
      Top             =   6000
      Width           =   1785
   End
End
Attribute VB_Name = "ObrasMO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Obra As Recordset
Dim ObMO As Recordset
Dim ObCos As Recordset
Dim Empleados As Recordset
Dim op As String * 1
Dim Permiso As String


Private Sub ApagarBotones()
    cmdAgr.Enabled = False
    cmdElim.Enabled = False
End Sub
Private Sub ApagarCampos()
    Text1.Enabled = False
    Combo1.Enabled = False
    Text2.Enabled = False
    Text4.Enabled = False
End Sub
Private Sub Grabar()
'    If IntText1.Text = 0 Then
'        If InStr(Permiso, "A") = 0 Then
'            MsgBox "No tiene autorización para dar de Alta", vbCritical
'            Exit Sub
'        End If
'    Else
'        If InStr(Permiso, "M") = 0 Then
'            MsgBox "No tiene autorización para Modificar", vbCritical
'            Exit Sub
'        End If
'    End If
        
    On Error GoTo ErrorHandler
    DBEngine.BeginTrans
        
        'Borro el detalle de la fecha, x si ya existía
        DB.Execute "Delete * from [OBRAS_DETALLE_MO] where [IDOBRA]= " & IntText1 _
            & " AND DateValue(Fecha) = DateValue('" & DateText3.Text & "')"
    
        For i = 0 To mFils - 1
        If Val(Matriz(3, i)) > 0 Then
            ObMO.AddNew
            ObMO("IdObra") = IntText1.Text
            ObMO("IdEmpleado") = Matriz(1, i)
            ObMO("Fecha") = DateText3.Text
            ObMO("Cant_Hs") = Matriz(3, i)
            ObMO("Costo_Hora") = Matriz(4, i)
            ObMO("Costo_Total") = Matriz(5, i)
            ObMO.Update
        End If
    Next i
    '---------------------------------------------
    
    DBEngine.CommitTrans
    Command3D2_Click
    Exit Sub

ErrorHandler:
    MsgBox "Operación Anulada", 16
    DBEngine.Rollback
    Command3D2_Click
    Exit Sub
End Sub

Private Sub Limpiar()
    IntText1.Locked = False: IntText1.Text = 0
    Text2 = ""
    BorroFechaL DateText1
    BorroFechaL DateText2
    BorroFechaL DateText3
    Option1.Value = False
    Option2.Value = False
    Combo12.Text = "": Combo12.Tag = ""
    '-------------------------------
    Command3D1.Enabled = False
    Command3D2.Enabled = False
    Command3D4.Enabled = True
    '-------------------------------
    LimpiarItem
    ApagarBotones
    
    mFils = -1
    mCols = 6
    Erase Matriz
    DBGrid1.Refresh
    
    If Not ObCos.BOF And Not ObCos.EOF Then
        ObCos.MoveFirst
        Text3.Text = ADecimal(gbSepDec, ObCos("Costo_hora"))
    Else
        Text3.Text = 0
    End If
End Sub


Private Sub LimpiarItem()
    Combo1.Tag = "": Combo1.Text = ""
    Text1.Text = ""
    Text2.Text = ""
    Text4.Text = ""
    op = ""
    ApagarCampos
End Sub

Private Sub PrenderBotones()
    cmdAgr.Enabled = True
    cmdElim.Enabled = True
End Sub

Private Sub PrenderCampos()
    Text1.Enabled = True
    Text2.Enabled = True
    Combo1.Enabled = True
    Text4.Enabled = True
End Sub
Private Sub TraerDatos()
    Command3D1.Enabled = True
    Command3D2.Enabled = True
    Command3D4.Enabled = False
    PrenderBotones
    '-------------------------------------------------------
    'Campos <<<
    IntText1 = Obra("IdObra")
    If IsDate(Obra("Fecha_Inicio")) Then DateText1.Text = Format(Obra("Fecha_inicio"), "dd/mm/yyyy")
    If IsDate(Obra("Fecha_Fin")) Then DateText2.Text = Format(Obra("Fecha_Fin"), "dd/mm/yyyy")
    If Obra("Descripcion") <> "" Then Combo12.Text = Obra("Descripcion")
    Select Case Obra("Estado")
        Case "I"
            Option1.Value = True
        Case "F"
            Option2.Value = True
    End Select
End Sub

Private Sub ValidarDatos()
    Valido Me, Obra, "Descripcion", Combo12.Text, "IdObra", Combo12
    If EncontroVal = 1 Then
        Combo12.Text = ""
        Combo12.Tag = ""
        Combo12.SetFocus
        Exit Sub
    End If
    
    If Not IsDate(DateText3) Then
        BorroFechaL DateText3
        EncontroVal = 1
        DateText3.SetFocus
        Exit Sub
    End If
    
End Sub

Private Sub Verificar()
End Sub












Private Sub cmdAgr_Click()
    op = "A"
    PrenderCampos
    ApagarBotones
    Text4.Text = Text3.Text
    Combo1.SetFocus
End Sub

Private Sub cmdElim_Click()
    op = "B"
    ApagarBotones
    Text1.Enabled = True
    Text1.Text = ""
    Text1.SetFocus
End Sub

Private Sub Combo1_GotFocus()
    Foco Combo1
End Sub


Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo1.Text <> "" Then
            BCombo Me, Combo1, "Empleados", "Descripcion", "Codigo", 2, "", Empleados
            If Combo1.Tag <> "" Then Text2.SetFocus
        End If
    End If
End Sub


Private Sub Combo12_GotFocus()
    Foco Combo12
End Sub

Private Sub Combo12_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo12.Text <> "" Then
            BCombo Me, Combo12, "Obras", "Descripcion", "IdObra", 2, "", Obra
            If Combo12.Tag <> "" Then
                IntText1.Text = Combo12.Tag
                'If IsDate(Obra("Fecha_inicio")) Then
                '    DateText1.Text = Obra("Fecha_inicio")
                'Else
                '    BorroFechaL DateText1
                'End If
                'If IsDate(Obra("Fecha_Fin")) Then
                '    DateText2.Text = Obra("Fecha_Fin")
                'Else
                '    BorroFechaL DateText2
                'End If
               TraerDatos
               DateText3.SetFocus
            End If
        End If
    End If
End Sub


Private Sub Command3D1_Click()
    EncontroVal = 0
    ValidarDatos
    If EncontroVal = 0 Then Grabar
End Sub


Private Sub Command3D2_Click()
    Limpiar
    Combo12.SetFocus
End Sub

Private Sub Command3D4_Click()
    gOC = 0
    BusqObra.Show 1
    If gOC > 0 Then
        IntText1 = gOC
        IntText1_KeyPress (13)
    End If
End Sub


Private Sub Command6_Click()
    LimpiarItem
    PrenderBotones
End Sub

Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText1 <> "" Then
            If IsDate(DateText1) Then
                If Command3D1.Enabled = True Then Command3D1.SetFocus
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
                If Command3D1.Enabled = True Then Command3D1.SetFocus
            Else
                BorroFechaL DateText2
            End If
        End If
    End If
End Sub





Private Sub DateText3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateText3.Text) Then
            LlenarGrid
            If cmdAgr.Enabled = True Then cmdAgr.SetFocus
        Else
            BorroFechaL DateText3
        End If
    End If
End Sub


Private Sub DBGrid1_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
     LeoDatos ByVal RowBuf, StartLocation, ByVal ReadPriorRows
End Sub


Private Sub Form_Activate()
  '  If InStr(Permiso, "C") = 0 Then
  '      MsgBox "No tiene autorización para Consultar", vbCritical
  '      Unload Me
  '  End If
End Sub

Sub LlenarGrid()
    Screen.MousePointer = 11
    mCols = 6
    mFils = -1
    Erase Matriz
    Set Snp = Nothing
    xCons = "Detalle_Obras_Fecha"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Ob = IntText1.Text
    Qry!Fec = DateText3.Text
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils = Snp.RecordCount
        ReDim Matriz(mCols, mFils)
        For i = 0 To mFils - 1
            Matriz(0, i) = i + 1
            Matriz(1, i) = Snp("IdEmpleado")
            Matriz(2, i) = Snp("Descripcion")
            Matriz(3, i) = Snp("Cant_Hs")
            Matriz(4, i) = Snp("Costo_Hora")
            Matriz(5, i) = Snp("CostoT")
            If i < mFils - 1 Then Snp.MoveNext
        Next i
    End If
    DBGrid1.Enabled = True
    DBGrid1.Refresh
    Screen.MousePointer = 0
End Sub


Private Sub ValidarItem()
    If Combo1.Text <> "" Then
        Valido Me, Empleados, "Descripcion", Combo1.Text, "Codigo", Combo1
        If EncontroVal = 1 Then
            Combo1.Text = ""
            Combo1.Tag = ""
            Combo1.SetFocus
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

    If IsNumeric(Text4) Then
        If CDbl(Text4) <= 0 Then
            EncontroVal = 1
            Text4.SetFocus
            Exit Sub
        End If
    Else
        EncontroVal = 1
        Text4.SetFocus
        Exit Sub
    End If

End Sub


Private Sub Renumerar()
    For i = 0 To mFils - 1
        Matriz(0, i) = i + 1
    Next i
End Sub

Private Sub AgregarItem()
    ApagarCampos
    PrenderBotones
    
    If op = "A" Then
        If mFils < 0 Then mFils = 0
        mFils = mFils + 1
        ReDim Preserve Matriz(mCols, mFils)
        '-----------------------------------
        Matriz(0, mFils - 1) = mFils
        Matriz(1, mFils - 1) = Combo1.Tag
        Matriz(2, mFils - 1) = Combo1.Text
        Matriz(3, mFils - 1) = Text2.Text
        Matriz(4, mFils - 1) = Text4.Text
        Matriz(5, mFils - 1) = CDbl(Text2.Text) * CDbl(Text4.Text)
        '-----------------------------------
    End If
    DBGrid1.Refresh
    DBGrid1.Enabled = True
    Text13 = ""
End Sub


Private Sub Form_Load()
    Set Obra = DB.OpenRecordset("Obras")
    Set Empleados = DB.OpenRecordset("Empleados")
    Set ObMO = DB.OpenRecordset("Obras_Detalle_MO")
    Set ObCos = DB.OpenRecordset("Obras_Costo_MO")
    
    Lleno Obra, Combo12, "Descripcion"
    Lleno Empleados, Combo1, "Descripcion"
    Limpiar
    'Permiso = qPermisos(gbNivel, "PED01")
End Sub




Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Erase Matriz
End Sub

Private Sub IntText1_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub IntText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(IntText1) Then
            Obra.Index = "IdObra"
            Obra.Seek "=", IntText1
            If Obra.NoMatch Then
                MsgBox "La Obra no existe", vbCritical
            Else
                IntText1.Locked = True
                TraerDatos
                DateText3.SetFocus
            End If
        Else
            IntText1 = 0
        End If
    End If
End Sub











Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text1.Text = "" Then Exit Sub
        If Not IsNumeric(Text1.Text) Then
            Text1.Text = ""
            Exit Sub
        End If
        If Val(Text1.Text) <= 0 Then
            Text1.Text = ""
            Exit Sub
        End If
        If Val(Text1.Text) > mFils Then
            Text1.Text = ""
            Exit Sub
        End If
        
        Fila = Val(Text1.Text) - 1
               
        Combo1.Text = Matriz(2, Fila)
        Combo1.Tag = Matriz(1, Fila)
        Text2.Text = Matriz(3, Fila)
        Text4.Text = Matriz(4, Fila)
                
        If op = "B" Then
            res = MsgBox("¿Confirma el borrado de " & Matriz(2, Fila) & " ?", 36)
            If res = 6 Then
                BorroFilaM DBGrid1, ByVal Fila, Matriz, mFils, mCols
                Renumerar
                DBGrid1.Refresh
            End If

            op = ""
            Fila = -1
            
            Combo1.Text = "": Combo1.Tag = ""
            Text1.Text = ""
            Text2.Text = ""
            
            LimpiarItem
            PrenderBotones
            
            If cmdAgr.Enabled = True Then cmdAgr.SetFocus
        End If
    End If
End Sub


Private Sub Text2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text2) Then
            If CDbl(Text2) >= 0 Then Text4.SetFocus
        Else
            Text2 = 0
        End If
    End If
End Sub


Private Sub Text3_Change()

End Sub

Private Sub Text4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text4.Text) Then
            If CDbl(Text4.Text) >= 0 Then
                EncontroVal = 0
                ValidarItem
                If EncontroVal = 0 Then
                    AgregarItem
                    LimpiarItem
                    PrenderBotones
                    If cmdAgr.Enabled = True Then cmdAgr.SetFocus
                End If
            End If
        Else
            Text4.Text = 0
        End If
    End If
End Sub


