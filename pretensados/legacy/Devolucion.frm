VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form Devolucion 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Devoluciones de artículos"
   ClientHeight    =   7035
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9135
   Icon            =   "Devolucion.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7035
   ScaleWidth      =   9135
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   5775
      Index           =   0
      Left            =   120
      TabIndex        =   11
      Top             =   120
      Width           =   8895
      Begin VB.ComboBox Combo1 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1800
         Locked          =   -1  'True
         Sorted          =   -1  'True
         TabIndex        =   2
         Text            =   "Combo1"
         Top             =   840
         Width           =   6015
      End
      Begin VB.TextBox Text2 
         Height          =   285
         Left            =   1800
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   3
         Text            =   "Text2"
         Top             =   1320
         Width           =   6015
      End
      Begin VB.TextBox Text6 
         Height          =   285
         Left            =   5280
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   5
         Text            =   "Text6"
         Top             =   1680
         Width           =   2535
      End
      Begin VB.TextBox Text3 
         Height          =   285
         Left            =   1800
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   4
         Text            =   "Text3"
         Top             =   1680
         Width           =   2895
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
         Left            =   1800
         TabIndex        =   0
         Text            =   "0"
         ToolTipText     =   "Número Interno"
         Top             =   360
         Width           =   1215
      End
      Begin MSMask.MaskEdBox DateText1 
         Height          =   300
         Left            =   6720
         TabIndex        =   1
         ToolTipText     =   "Fecha del remito"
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
      Begin MSDBGrid.DBGrid DBGrid1 
         Height          =   3015
         Left            =   240
         OleObjectBlob   =   "Devolucion.frx":058A
         TabIndex        =   6
         Top             =   2520
         Width           =   8415
      End
      Begin VB.Label Label8 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Dirección"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   960
         TabIndex        =   17
         Top             =   1320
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
         Left            =   4800
         TabIndex        =   16
         Top             =   1680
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
         Left            =   960
         TabIndex        =   15
         Top             =   1680
         Width           =   390
      End
      Begin VB.Label Label10 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   960
         TabIndex        =   14
         Top             =   840
         Width           =   480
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
         Left            =   960
         TabIndex        =   13
         Top             =   360
         Width           =   780
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha devolución:"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   5160
         TabIndex        =   12
         Top             =   360
         Width           =   1320
      End
   End
   Begin VB.Frame Frame4 
      Height          =   855
      Left            =   120
      TabIndex        =   10
      Top             =   6000
      Width           =   8895
      Begin VB.CommandButton Command3D4 
         Appearance      =   0  'Flat
         Caption         =   "&Traer Remito"
         Height          =   495
         Left            =   6840
         TabIndex        =   9
         Top             =   240
         Width           =   1245
      End
      Begin VB.CommandButton Command3D1 
         Appearance      =   0  'Flat
         Caption         =   "&Grabar"
         Height          =   495
         Left            =   720
         TabIndex        =   7
         ToolTipText     =   "Guarda los cambios efectuados"
         Top             =   240
         Width           =   1245
      End
      Begin VB.CommandButton Command3D2 
         Appearance      =   0  'Flat
         Cancel          =   -1  'True
         Caption         =   "&Cancelar"
         Height          =   495
         Left            =   2040
         TabIndex        =   8
         ToolTipText     =   "Cancela las modificaciones"
         Top             =   240
         Width           =   1245
      End
   End
End
Attribute VB_Name = "Devolucion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim CurFrame As Integer
Dim Fila As Long
Dim Clte As Recordset
Dim TIva As Recordset
Dim Artic As Recordset
Dim Remito As Recordset
Dim ItRem As Recordset
Dim Contador As Recordset
Dim OC As Recordset
Dim ItOC As Recordset
Dim VtOC As Recordset
Dim Stock As Recordset
Dim HiStock As Recordset
Dim StoA As Recordset
Dim MovA As Recordset
Dim qChq As QueryDef
Dim sChq As Recordset
Dim MatOC()
Dim FilOC As Long
Dim Permiso As String




Private Sub CheqEstado()
    'Chequeo el estado de las OC
    OC.Index = "Nro-Int"
    Set sChq = Nothing
    Set qChq = DB.QueryDefs("Chequeo Estado OC")
    For o = 0 To FilOC - 1
        qChq!Nro = MatOC(o)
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
                    OC.Seek "=", MatOC(o)
                    If Not OC.NoMatch Then
                        OC.Edit
                        OC("Estado") = "P"
                        OC.Update
                    End If
                Else
                    'Encontró alguna entrega -> Puede ser Total o Parcial
                    'Me fijo si hay alguna cantidad menor a la total
                    .MoveFirst
                    Criterio = "Cantidad > [Cant-Ent]"
                    .FindFirst Criterio
                    If .NoMatch Then
                        'Se entregó todo -> OC entregada totalmente
                        OC.Seek "=", MatOC(o)
                        If Not OC.NoMatch Then
                            OC.Edit
                            OC("Estado") = "ET"
                            OC.Update
                        End If
                    Else
                        'Algo quedó sin entregar -> OC parcialmente entregada
                        OC.Seek "=", MatOC(o)
                        If Not OC.NoMatch Then
                            OC.Edit
                            OC("Estado") = "EP"
                            OC.Update
                        End If
                    End If
                End If
            End With
        End If
    Next o
End Sub
Private Sub DatosClte()
    Clte.Index = "Codigo"
    Clte.Seek "=", Combo1.Tag
    If Not Clte.NoMatch Then
        If Clte("Direccion") <> "" Then Text2 = Clte("Direccion")
        Traigo Me, TIva, "Codigo", Clte("Iva"), "Descripcion", Text3
        If Clte("Cuit") <> "" Then Text6 = Clte("Cuit")
    End If
End Sub

Private Sub Grabar()
    If InStr(Permiso, "M") = 0 Then
        MsgBox "No tiene autorización para Modificar", vbCritical
        Exit Sub
    End If
        
    'Deshabilito el handler porque sino no puedo actualizar stocks ni ítems
    'On Error GoTo ErrorHandler
    'DBengine.BeginTrans
    Remito.Index = "Nro-Int"    '<<<
    Remito.Seek "=", Trim(IntText1)     '<<<
    Remito.Edit '<<<
    Remito("Estado") = "P"  '??? VER
    Remito.Update  '<<<
    
    '---------------------------------------------
    ItOC.Index = "Nro+Art"
    OC.Index = "Nro-Int"
    VtOC.Index = "Id"
    Stock.Index = "Articulo"
    HiStock.Index = "Fecha+Art"
    StoA.Index = "Articulo"
    ItRem.Index = "Nro+Art"
    
    For i = 0 To mFils - 1
        If Val(Matriz(3, i)) > 0 Then
            'Actualizo el ítem del remito
            ItRem.Seek "=", IntText1.Text, Matriz(1, i)
            If Not ItRem.NoMatch Then
                ItRem.Edit
                ItRem("Cant_devuelta") = Val(Matriz(3, i))
                ItRem("Fec_devolucion") = DateText1.Text
                ItRem("Cantidad") = ItRem("Cantidad") - Val(Matriz(3, i))
                ItRem.Update
            End If
        
            'Recompongo la OC si corresponde
            If Val(Matriz(9, i)) > 0 Then
                'Venía de una OC
                VtOC.Seek "=", Matriz(9, i)
                If Not VtOC.NoMatch Then
                    CE = Val(VtOC("Cant-Ent")) - Val(Matriz(3, i))
                    If Val(CE) < 0 Then CE = 0
                    VtOC.Edit
                    VtOC("Cant-Ent") = CE
                    VtOC("Cant_devuelta") = Val(Matriz(3, i))
                    VtOC("Fec_devolucion") = DateText1.Text
                    VtOC.Update
                End If
                
                ItOC.Seek "=", Matriz(6, i), Matriz(1, i)
                If Not ItOC.NoMatch Then
                    CE = Val(ItOC("Cant-Ent")) - Val(Matriz(3, i))
                    If Val(CE) < 0 Then CE = 0
                    ItOC.Edit
                    ItOC("Cant-Ent") = CE
                    ItOC("Cant_devuelta") = Val(Matriz(3, i))
                    ItOC("Fec_devolucion") = DateText1.Text
                    ItOC.Update
                End If
            End If
        
            'Repongo stock
            Stock.Seek "=", Matriz(1, i)
            If Stock.NoMatch Then
                Stock.AddNew
                Stock("Articulo") = Matriz(1, i)
                Stock("Stock-Ini") = Matriz(3, i)
                Stock("Stock-Act") = Matriz(3, i)
                Stock.Update
            Else
                Stock.Edit
                Stock("Stock-Act") = Stock("Stock-Act") + Val(Matriz(3, i))
                Stock.Update
                Hay = Stock("Stock-Act")
            End If
                        
            StoA.Seek "=", Matriz(1, i)
            If StoA.NoMatch Then
                StoA.AddNew
                StoA("Articulo") = Matriz(1, i)
                StoA("Cantidad") = Matriz(3, i)
                StoA("Fecha") = DateText1
                StoA.Update
            Else
                StoA.Edit
                StoA("Cantidad") = StoA("Cantidad") + Matriz(3, i)
                If DateValue(DateText1) > DateValue(StoA("Fecha")) Then StoA("Fecha") = DateText1
                StoA.Update
            End If
        
            'Actualizo stock histórico
            HiStock.Seek "=", DateText1.Text, Matriz(1, i)
            If HiStock.NoMatch Then
                HiStock.AddNew
                HiStock("Fecha") = DateText1.Text
                HiStock("Articulo") = Matriz(1, i)
                HiStock("Lista") = gListaC
            Else
                HiStock.Edit
            End If
            HiStock("Stock") = Hay
            HiStock.Update
                        
            'Agrego el movimiento
            MovA.AddNew
            MovA("Articulo") = Matriz(1, i)
            MovA("Cantidad") = Val(Matriz(3, i))
            MovA("Fecha") = DateText1
            MovA("Remito") = IntText1
            MovA("Lote_Prod") = 0
            MovA("Tipo_mov") = "D"
            MovA("Sentido") = "E"
            MovA.Update
            
        End If
    Next i
    CheqEstado
    
    'DBEngine.CommitTrans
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
    Erase MatOC
    FilOC = -1
    IntText1.Locked = False: IntText1.Text = 0
    Combo1.Text = "": Combo1.Tag = ""
    Text2 = ""
    Text3 = ""
    Text6 = ""
    BorroFechaL DateText1
    '-------------------------------
    Command3D1.Enabled = False
    Command3D2.Enabled = False
    Command3D4.Enabled = True
    '-------------------------------
    mFils = -1
    mCols = 12
    Erase Matriz
    DBGrid1.Enabled = False
    DBGrid1.Refresh
    CurFrame = 1
    Frame1(0).Visible = True
End Sub


Private Sub TraerDatos()
    Command3D1.Enabled = True
    Command3D2.Enabled = True
    Command3D4.Enabled = False
    '-------------------------------------------------------
    'Campos <<<
    IntText1 = Remito("Nro-Int")
    Traigo Me, Clte, "Codigo", Remito("Cliente"), "Razon-Social", Combo1
    DatosClte
End Sub

Private Sub ValidarDatos()
    If mFils <= 0 Then
        EncontroVal = 1
        MsgBox "No hay artículos seleccionados", vbExclamation
        Exit Sub
    End If
    Hay = 0
    For i = 0 To mFils - 1
        If Val(Matriz(3, i)) > 0 Then
            Hay = 1
            Exit For
        End If
    Next i
    If Hay = 0 Then
        EncontroVal = 1
        MsgBox "No hay artículos seleccionados", vbExclamation
        Exit Sub
    End If
    If Not IsDate(DateText1) Then
        BorroFechaL DateText1
        EncontroVal = 1
        DateText1.SetFocus
        Exit Sub
    End If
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

Private Sub Command3D4_Click()
    gOC = 0
    BusqRem.Show 1
    If gOC > 0 Then
        IntText1 = gOC
         IntText1_KeyPress (13)
    End If
End Sub











Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateText1) Then
            If Command3D1.Enabled = True Then Command3D1.SetFocus
        Else
            BorroFechaL DateText1
        End If
    End If
End Sub


Private Sub DBGrid1_AfterColUpdate(ByVal ColIndex As Integer)
    If ColIndex = 3 Then
        If DBGrid1.Columns(8).Value = mFils - 1 Then
            SendKeys "{UP}", True
        Else
            SendKeys "{DOWN}", True
        End If
        'Parche trucho
        If DBGrid1.Columns(8).Value = 0 Then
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
            If Val(DBGrid1.Columns(3).Value) > Val(DBGrid1.Columns(2).Value) Then
                Cancel = True
                MsgBox "Debe ingresar una cantidad menor"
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

Private Sub Form_Load()
    Set Clte = DB.OpenRecordset("Clientes")
    Set TIva = DB.OpenRecordset("Iva")
    Set Artic = DB.OpenRecordset("Articulos")
    Set Remito = DB.OpenRecordset("Remitos")
    Set ItRem = DB.OpenRecordset("Remitos Items")
    Set Contador = DB.OpenRecordset("Contador Remitos")
    Set OC = DB.OpenRecordset("Ordenes Compra")
    Set ItOC = DB.OpenRecordset("OC Items")
    Set VtOC = DB.OpenRecordset("OC Vtos")
    Set Stock = DB.OpenRecordset("Stocks")
    Set HiStock = DB.OpenRecordset("Stock Historico")
    Set StoA = DB.OpenRecordset("Stock_Art")
        StoA.Index = "Articulo"
    Set MovA = DB.OpenRecordset("Stock_Art_Mov")

     Limpiar
    Permiso = qPermisos(ByVal gbNivel, "PED02")
End Sub








Sub LlenarGrid()
    Screen.MousePointer = 11
    mCols = 12
    mFils = -1
    Erase Matriz
    Erase MatOC
    FilOC = 0
    Set Snp = Nothing
    xCons = "Items del Remito"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Nro = IntText1
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        '---------------
        'Matriz de órdenes
        FilOC = 1
        ReDim MatOC(FilOC)
        MatOC(FilOC - 1) = Snp("Nro-OC")
        OCAnt = Snp("Nro-OC")
        '---------------
        mFils = Snp.RecordCount
        ReDim Matriz(mCols, mFils)
        For i = 0 To mFils - 1
            '-----------
            If Snp("Nro-OC") <> OCAnt And Snp("Nro-OC") > 0 Then
                FilOC = FilOC + 1
                ReDim Preserve MatOC(FilOC)
                MatOC(FilOC - 1) = Snp("Nro-OC")
                OCAnt = Snp("Nro-OC")
            End If
            '-----------
            Matriz(0, i) = Snp("Identificacion")
            Matriz(1, i) = Snp("Articulo")
            Matriz(2, i) = Snp("Cantidad")
            Matriz(3, i) = 0    'No le pongo Snp("Cant_devuelta") por si sigue devolviendo
            Matriz(4, i) = Format(Snp("Imp-Unit"), "Fixed")
            Matriz(5, i) = Format(Snp("Imp-Total"), "Fixed")
            Matriz(6, i) = Snp("Nro-OC")
            Matriz(7, i) = Snp("Numero")
            Matriz(8, i) = i
            Matriz(9, i) = Snp("IdItem_OC")
            If i < mFils - 1 Then Snp.MoveNext
        Next i
    End If
    DBGrid1.Enabled = True
    DBGrid1.Refresh
    Screen.MousePointer = 0
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Erase Matriz
    Erase MatOC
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
                MsgBox "El Remito no existe", vbCritical
            Else
                IntText1.Locked = True
                TraerDatos
                LlenarGrid
                DateText1.SetFocus
            End If
        Else
            IntText1 = 0
        End If
    End If
End Sub


















