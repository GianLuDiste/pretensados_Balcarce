VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Begin VB.Form OCAjuste 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Orden de Compra (Ajustes)"
   ClientHeight    =   7365
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10545
   Icon            =   "OCAjuste.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7365
   ScaleWidth      =   10545
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command3D2 
      Appearance      =   0  'Flat
      Caption         =   "Cancelar"
      Height          =   615
      Left            =   9120
      Picture         =   "OCAjuste.frx":23D2
      Style           =   1  'Graphical
      TabIndex        =   25
      ToolTipText     =   "Cancelar las modificaciones"
      Top             =   6600
      Width           =   1050
   End
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Caption         =   "Grabar"
      Height          =   615
      Left            =   9120
      Picture         =   "OCAjuste.frx":26DC
      Style           =   1  'Graphical
      TabIndex        =   24
      ToolTipText     =   "Guardar los cambios"
      Top             =   6000
      Width           =   1050
   End
   Begin VB.Frame Frame2 
      Height          =   1215
      Index           =   0
      Left            =   120
      TabIndex        =   16
      Top             =   6000
      Width           =   8655
      Begin VB.ComboBox Combo1 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   3360
         Sorted          =   -1  'True
         TabIndex        =   8
         Text            =   "Combo1"
         Top             =   720
         Width           =   4815
      End
      Begin VB.ComboBox Combo3 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1320
         Sorted          =   -1  'True
         TabIndex        =   5
         Text            =   "Combo3"
         Top             =   360
         Width           =   4695
      End
      Begin VB.TextBox Text7 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   7320
         MaxLength       =   50
         TabIndex        =   6
         Text            =   "0"
         ToolTipText     =   "Cantidad pendiente"
         Top             =   360
         Width           =   825
      End
      Begin VB.TextBox Text9 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1320
         MaxLength       =   50
         TabIndex        =   7
         Text            =   "0"
         Top             =   720
         Width           =   1095
      End
      Begin VB.TextBox Text10 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1440
         MaxLength       =   50
         TabIndex        =   17
         Text            =   "0"
         Top             =   240
         Visible         =   0   'False
         Width           =   825
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Destino"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   2640
         TabIndex        =   22
         Top             =   720
         Width           =   540
      End
      Begin VB.Label Label16 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Pcio. Unit."
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   480
         TabIndex        =   20
         Top             =   720
         Width           =   735
      End
      Begin VB.Label Label15 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Cant. Pdte."
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   6360
         TabIndex        =   19
         Top             =   360
         Width           =   795
      End
      Begin VB.Label Label13 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Artículo"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   480
         TabIndex        =   18
         Top             =   360
         Width           =   555
      End
   End
   Begin VB.Frame Frame1 
      Height          =   975
      Index           =   0
      Left            =   120
      TabIndex        =   9
      Top             =   0
      Width           =   10335
      Begin VB.TextBox Text2 
         Height          =   285
         Left            =   4560
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   2
         Text            =   "Text2"
         Top             =   360
         Width           =   5535
      End
      Begin VB.TextBox Text1 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2520
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   1
         Text            =   "0"
         ToolTipText     =   "Nro. de la OC"
         Top             =   360
         Width           =   1215
      End
      Begin VB.TextBox IntText1 
         Alignment       =   2  'Center
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   720
         Locked          =   -1  'True
         TabIndex        =   0
         Text            =   "0"
         ToolTipText     =   "Número Interno"
         Top             =   360
         Width           =   1095
      End
      Begin VB.Label Label10 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   3960
         TabIndex        =   15
         Top             =   360
         Width           =   480
      End
      Begin VB.Label Label21 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nº OC"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   1920
         TabIndex        =   11
         Top             =   360
         Width           =   450
      End
      Begin VB.Label Label28 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nº Int."
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   240
         TabIndex        =   10
         Top             =   360
         Width           =   450
      End
   End
   Begin VB.Frame Frame1 
      Height          =   4815
      Index           =   1
      Left            =   120
      TabIndex        =   12
      Top             =   960
      Width           =   10335
      Begin VB.CommandButton Command1 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   480
         Picture         =   "OCAjuste.frx":275D
         Style           =   1  'Graphical
         TabIndex        =   28
         ToolTipText     =   "Modificar"
         Top             =   4200
         Width           =   735
      End
      Begin VB.CommandButton Command3 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   1320
         Picture         =   "OCAjuste.frx":2CE7
         Style           =   1  'Graphical
         TabIndex        =   27
         ToolTipText     =   "Eliminar"
         Top             =   4200
         Width           =   765
      End
      Begin VB.CommandButton Command2 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   9000
         Picture         =   "OCAjuste.frx":3271
         Style           =   1  'Graphical
         TabIndex        =   26
         ToolTipText     =   "Agregar"
         Top             =   4200
         Width           =   1050
      End
      Begin VB.TextBox Text8 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   5760
         MaxLength       =   50
         TabIndex        =   23
         Text            =   "0"
         Top             =   4320
         Visible         =   0   'False
         Width           =   1095
      End
      Begin MSDBGrid.DBGrid DBGrid2 
         Height          =   3735
         Left            =   240
         OleObjectBlob   =   "OCAjuste.frx":37FB
         TabIndex        =   3
         Top             =   360
         Width           =   9855
      End
      Begin VB.Frame Frame5 
         Height          =   615
         Left            =   2280
         TabIndex        =   13
         Top             =   4080
         Width           =   855
         Begin VB.TextBox Text12 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   360
            TabIndex        =   4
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
            TabIndex        =   14
            Top             =   240
            Width           =   105
         End
      End
   End
   Begin VB.Label Label17 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "xxxxxxxxxx"
      ForeColor       =   &H000000C0&
      Height          =   315
      Left            =   240
      TabIndex        =   21
      Top             =   5760
      Width           =   720
   End
End
Attribute VB_Name = "OCAjuste"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim op As String
Dim Fila As Long
Dim OC As Recordset
Dim OCIt As Recordset
Dim OCVt As Recordset
Dim Artic As Recordset
Dim Dest As Recordset

Private Sub AgregoItem()
    ApagoCampos
    PrendoBotones
    If mFils2 < 0 Then mFils2 = 0
    mFils2 = mFils2 + 1
    ReDim Preserve Matriz2(mCols2, mFils2)
    '--------------------
    Matriz2(0, mFils2 - 1) = Combo3.Text
    Matriz2(1, mFils2 - 1) = Combo3.Tag
    Matriz2(2, mFils2 - 1) = Text7
    Matriz2(3, mFils2 - 1) = ADecimal(gbSepDec, CDbl(Text9.Text))
    Matriz2(4, mFils2 - 1) = ADecimal(gbSepDec, CDbl(Text7.Text) * CDbl(Text9.Text))
    Matriz2(5, mFils2 - 1) = mFils2     '- 1
    Matriz2(6, mFils2 - 1) = 0
    Matriz2(7, mFils2 - 1) = Combo1.Tag
    Matriz2(8, mFils2 - 1) = Combo1.Text
    Text8.Text = ADecimal(gbSepDec, CDbl(Text8.Text) + CDbl(Matriz2(4, mFils2 - 1)))
    '--------------------
    DBGrid2.Refresh
    DBGrid2.Enabled = True
End Sub


Private Sub EditoItem()
    ApagoCampos
    PrendoBotones
    Fila = Val(Text12) - 1
    '--------------------
    Matriz2(0, Fila) = Combo3.Text
    Matriz2(1, Fila) = Combo3.Tag
    Matriz2(3, Fila) = ADecimal(gbSepDec, CDbl(Text9))
    Matriz2(4, Fila) = ADecimal(gbSepDec, CDbl(Text10.Text) * CDbl(Text9.Text))
    Text8.Text = ADecimal(gbSepDec, CDbl(Text8.Text) + CDbl(Matriz2(4, Fila)))
    Matriz2(6, Fila) = CDbl(Text10.Text) - CDbl(Text7.Text)
    Matriz2(7, Fila) = Combo1.Tag
    Matriz2(8, Fila) = Combo1.Text
    '--------------------
    DBGrid2.Refresh
    DBGrid2.Enabled = True
    Frame5.Visible = False
End Sub

Private Sub Grabo()
    'On Error GoTo ErrorHandler
    DBEngine.BeginTrans
    DB.Execute "Delete * from [OC ITEMS] where [NRO-OC]= " & IntText1
    DB.Execute "Delete * from [OC VTOS] where [NRO-OC]= " & IntText1
  
    'Cabecera OC
    OC.Index = "Nro-Int"    '<<<
    OC.Seek "=", Trim(IntText1)     '<<<
    OC.Edit '<<<
    OC("Imp-Total") = CDbl(Text8.Text)
    OC.Update  '<<<
    '---------------------------------------------
    'Ítems
    For i = 0 To mFils2 - 1
        OCVt.AddNew
        OCVt("Nro-OC") = IntText1
        OCVt("Articulo") = Matriz2(1, i)
        OCVt("Cantidad") = CDbl(Matriz2(2, i))
        OCVt("Imp-Unit") = CDbl(Matriz2(3, i))
        OCVt("Imp-Total") = CDbl(Matriz2(4, i))
        OCVt("Cant-Ent") = CDbl(Matriz2(6, i))
        OCVt("Destino") = Val(Matriz2(7, i))
        If IsDate(Matriz2(9, i)) Then OCVt("Fec-Vto") = Matriz2(9, i)
        OCVt.Update
    Next i
    
    'Totalizo ítems
    xCons = "OC Items Totalizados"
    Set qIT = DB.QueryDefs(xCons)
    qIT!Nro = IntText1
    Set sIT = qIT.OpenRecordset(dbOpenSnapshot)
    If sIT.RecordCount > 0 Then
        sIT.MoveFirst
        Do Until sIT.EOF
            OCIt.AddNew
            OCIt("Nro-OC") = IntText1
            OCIt("Articulo") = sIT("Articulo")
            OCIt("Cantidad") = sIT("SumaDeCantidad")
            OCIt("Imp-Unit") = sIT("PromedioDeImp-Unit")
            OCIt("Imp-Total") = sIT("SumaDeImp-Total")
            OCIt("Cant-Ent") = sIT("SumaDeCant-Ent")
            OCIt.Update
            sIT.MoveNext
        Loop
    End If
    
    DBEngine.CommitTrans
    CheqEstado
    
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
    IntText1.Text = 0
    Text1.Text = ""
    Text2.Text = ""
    Text12.Text = ""
    Text7.Text = ""
    Text8.Text = "0.00"
    Text9.Text = ""
    Text10.Text = ""
    Combo3.Clear: Combo3.Tag = "": Combo3.Text = ""
    Combo1.Clear: Combo1.Tag = "": Combo1.Text = ""
    Label17.Caption = ""
    ApagoCampos
    Command2.Enabled = False
    Command3.Enabled = False
    Command1.Enabled = False
    mFils2 = -1
    mCols2 = 10
    Erase Matriz2
    DBGrid2.Enabled = False
    DBGrid2.Refresh
    Frame5.Visible = False
End Sub

Private Sub CheqEstado()
    'Chequeo el estado de las OC
    OC.Index = "Nro-Int"
    Set sChq = Nothing
    Set qChq = DB.QueryDefs("Chequeo Estado OC")
    qChq!Nro = IntText1
    Set sChq = qChq.OpenRecordset(dbOpenSnapshot)
    If sChq.RecordCount > 0 Then
        With sChq
            'Me fijo si está Pendiente
            Criterio = "[Cant-Ent] > 0"
            .MoveFirst
            'Encuentra el primer registro que coincide con la cadena de búsqueda.
            .FindFirst Criterio
            If .NoMatch Then
                'Ninguna cantidad entregada > 0 -> OC Pdte.
                OC.Seek "=", IntText1
                If Not OC.NoMatch Then
                    OC.Edit
                    OC("Estado") = "P"
                    OC.Update
                    Est = "P"
                End If
            Else
                'Encontró alguna entrega -> Puede ser Total o Parcial
                'Me fijo si hay alguna cantidad menor a la total
                .MoveFirst
                Criterio = "Cantidad > [Cant-Ent]"
                .FindFirst Criterio
                If .NoMatch Then
                    'Se entregó todo -> OC entregada totalmente
                    OC.Seek "=", IntText1
                    If Not OC.NoMatch Then
                        OC.Edit
                        OC("Estado") = "ET"
                        OC.Update
                        Est = "ET"
                    End If
                Else
                    'Algo quedó sin entregar -> OC parcialmente entregada
                    OC.Seek "=", IntText1
                    If Not OC.NoMatch Then
                        OC.Edit
                        OC("Estado") = "EP"
                        OC.Update
                        Est = "EP"
                    End If
                End If
            End If
        End With
    End If
    
    Select Case Est
        Case "P"
            OrdenC.Option1.Value = True
            OrdenC.Option2.Value = False
            OrdenC.Option3.Value = False
        Case "EP"
            OrdenC.Option1.Value = False
            OrdenC.Option2.Value = True
            OrdenC.Option3.Value = False
        Case "ET"
            OrdenC.Option1.Value = False
            OrdenC.Option2.Value = False
            OrdenC.Option3.Value = True
    End Select
End Sub


Private Sub ValidoDatos()
    If mFils2 <= 0 Then
        EncontroVal = 1
        MsgBox "No hay artículos cargados", vbExclamation
        Exit Sub
    End If
End Sub
Private Sub ValidoItem()
    Valido Me, Artic, "Identificacion", Combo3.Text, "Codigo", Combo3
    If EncontroVal = 1 Then
        Combo3.Text = ""
        Combo3.Tag = ""
        Combo3.SetFocus
        Exit Sub
    End If
    If Val(Text7.Text) < 0 Then
        EncontroVal = 1
        Text7.SetFocus
        Exit Sub
    End If
    If Val(Text7.Text) > Val(Text10.Text) Then
        EncontroVal = 1
        Text7.SetFocus
        Exit Sub
    End If
    If CDbl(Text9.Text) < 0 Then
        EncontroVal = 1
        Exit Sub
    End If
    Valido Me, Dest, "Descripcion", Combo1.Text, "Codigo", Combo1
    If EncontroVal = 1 Then
        Combo1.Text = ""
        Combo1.Tag = ""
        Combo1.SetFocus
        Exit Sub
    End If
End Sub








Private Sub Combo1_GotFocus()
    Foco Combo1
End Sub


Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo1, "Ciudades", "DESCRIPCION", "CODIGO", 2, "", Dest
        If Combo1.Tag <> "" Then
            EncontroVal = 0
            ValidoItem
            If EncontroVal = 0 Then
                If op = "A" Then
                    AgregoItem
                Else
                    EditoItem
                End If
            Else
                ApagoCampos
                PrendoBotones
            End If
            Combo3.Clear: Combo3.Text = "": Combo3.Tag = ""
            Text7 = "": Text9 = "": Text10 = ""
            Combo1.Clear: Combo1.Text = "": Combo1.Tag = ""
            If Command1.Enabled = True Then Command1.SetFocus
        End If
    End If
End Sub


Private Sub Combo3_GotFocus()
    Foco Combo3
End Sub


Private Sub Combo3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo3, "Articulos", "IDENTIFICACION", "CODIGO", 2, "", Artic
        If Combo3.Tag <> "" Then Text7.SetFocus
    End If
End Sub


Private Sub Command1_Click()
    op = "M"
    Text12 = ""
    Frame5.Visible = True
    Text12.SetFocus
End Sub

Private Sub Command2_Click()
    PrendoCampos
    ApagoBotones
    Label17.Caption = "Agregando ..."
    op = "A"
    Combo3.SetFocus
End Sub

Private Sub Command3_Click()
    op = "B"
    Text12 = ""
    Frame5.Visible = True
    Text12.SetFocus
End Sub


Private Sub Command3D1_Click()
    EncontroVal = 0
    ValidoDatos
    If EncontroVal = 0 Then
        r = MsgBox("¿Confirma la operación?", vbYesNo)
        If r = 6 Then Grabo
    End If
End Sub


Private Sub Command3D2_Click()
    Limpio
    Unload Me
End Sub




Private Sub DBGrid2_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    LeoDatosM ByVal RowBuf, StartLocation, ByVal ReadPriorRows, Matriz2, mFils2
End Sub


Private Sub Form_Activate()
    IntText1_KeyPress (13)
    If Command1.Enabled = True Then Command1.SetFocus
End Sub

Private Sub Form_Load()
    Set OC = DB.OpenRecordset("Ordenes Compra")
    Set OCIt = DB.OpenRecordset("OC Items")
    Set OCVt = DB.OpenRecordset("OC Vtos")
    Set Artic = DB.OpenRecordset("Articulos")
    Set Dest = DB.OpenRecordset("Ciudades")
    Limpio
End Sub
Private Sub Renumero()
    For i = 0 To mFils2 - 1
        Matriz2(5, i) = i + 1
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
    Combo1.Enabled = True
End Sub


Private Sub ApagoCampos()
    Text7.Enabled = False
    Text9.Enabled = False
    Combo3.Enabled = False
    Combo1.Enabled = False
End Sub


Sub LlenoGrid()
    Screen.MousePointer = 11
    mCols2 = 10
    mFils2 = -1
    Erase Matriz2
    Set Snp = Nothing
    xCons = "OC Vencimientos"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Nro = IntText1
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils2 = Snp.RecordCount
        ReDim Matriz2(mCols2, mFils2)
        For i = 0 To mFils2 - 1
            Matriz2(0, i) = Snp("Identificacion")
            Matriz2(1, i) = Snp("Articulo")
            Matriz2(2, i) = Snp("Cantidad")
            Matriz2(3, i) = Format(Snp("Imp-Unit"), "Fixed")
            Matriz2(4, i) = Format(Snp("Imp-Total"), "Fixed")
            Matriz2(5, i) = i + 1
            Matriz2(6, i) = Snp("Cant-Ent")
            Matriz2(7, i) = Snp("Destino")
            Matriz2(8, i) = Snp("Descripcion")
            Matriz2(9, i) = Snp("Fec-Vto")
            If i < mFils2 - 1 Then Snp.MoveNext
        Next i
    End If
    DBGrid2.Enabled = True
    DBGrid2.Refresh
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
            If Not OC.NoMatch Then
                LlenoGrid
                Command2.Enabled = True
                Command3.Enabled = True
                Command1.Enabled = True
'                Command3D2.SetFocus
            End If
        Else
            IntText1 = 0
        End If
    End If
End Sub


Private Sub PrendoBotones()
    Command2.Enabled = True
    Command3.Enabled = True     'antes no
    Command1.Enabled = True
End Sub


Private Sub Text12_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Not IsNumeric(Text12) Then
            Text12 = ""
            Frame5.Visible = False
            Exit Sub
        End If
        X = Val(Text12)       'X = #
        fff = -1
        For k = 0 To mFils2 - 1
            If Val(Matriz2(5, k)) = X Then
                fff = k
                Impor = CDbl(Matriz2(4, k))
                Exit For
            End If
        Next k
        If fff >= 0 Then
            If op = "B" Then
'                If Val(Matriz2(6, fff)) > 0 Then
'                    MsgBox "Este artículo ha sido entregado. No puede borrarse", vbCritical
'                Else
                    r = MsgBox("¿Confirma la eliminación del ítem " & Matriz2(0, fff) & "?", 36)
                    If r = 6 Then
                        Text8.Text = ADecimal(gbSepDec, CDbl(Text8) - Impor)
                        BorroFilaM DBGrid2, ByVal fff, Matriz2, mFils2, mCols2
                        Renumero
                    End If
'                End If
                Text12 = ""
                op = ""
                ApagoCampos
                PrendoBotones
                Frame5.Visible = False
                DBGrid2.Refresh
                If Command1.Enabled = True Then Command1.SetFocus
            Else
                Text8.Text = ADecimal(gbSepDec, CDbl(Text8.Text) - Impor)
                Combo3.Text = Matriz2(0, fff)
                Combo3.Tag = Matriz2(1, fff)
                'Text7 = Matriz2(2, fff)
                Text7.Text = CDbl(Matriz2(2, fff)) - CDbl(Matriz2(6, fff))
                Text9.Text = ADecimal(gbSepDec, CDbl(Matriz2(3, fff)))
                'Text10 = Matriz2(6, fff)
                Text10.Text = Matriz2(2, fff)
                Combo1.Tag = Matriz2(7, fff)
                If Not IsNull(Matriz2(8, fff)) Then Combo1.Text = Matriz2(8, fff)
                PrendoCampos
                ApagoBotones
                Combo3.SetFocus
            End If
        End If
    End If
End Sub


Private Sub Text7_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text7.Text) Then
            If Val(Text7.Text) >= 0 Then
                If Val(Text7.Text) > Val(Text10.Text) Then
                    Text7.Text = Text10.Text
                Else
                    Text9.SetFocus
                End If
            End If
        Else
            Text7.Text = ""
        End If
    End If
End Sub


Private Sub Text9_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text9.Text) Then
            If CDbl(Text9.Text) >= 0 Then Combo1.SetFocus
        Else
            Text9.Text = ""
        End If
    End If
End Sub


