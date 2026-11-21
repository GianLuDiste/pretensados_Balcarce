VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form ProDiaria 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Producción Diaria"
   ClientHeight    =   7275
   ClientLeft      =   300
   ClientTop       =   1080
   ClientWidth     =   9765
   HelpContextID   =   120
   Icon            =   "prodia.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7275
   ScaleWidth      =   9765
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   6000
      Picture         =   "prodia.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Guardar los cambios"
      Top             =   120
      Width           =   810
   End
   Begin VB.CommandButton Command3D2 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   6840
      Picture         =   "prodia.frx":04C3
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Cancelar las modificaciones"
      Top             =   120
      Width           =   810
   End
   Begin VB.TextBox Text8 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   3120
      Locked          =   -1  'True
      MaxLength       =   20
      TabIndex        =   1
      Text            =   "Text8"
      Top             =   240
      Width           =   975
   End
   Begin VB.CommandButton Command3D3 
      Appearance      =   0  'Flat
      Caption         =   "&Producción mes"
      Height          =   495
      Left            =   7800
      Picture         =   "prodia.frx":07CD
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   120
      Width           =   1575
   End
   Begin MSDBGrid.DBGrid DBGrid1 
      Height          =   5415
      Left            =   240
      OleObjectBlob   =   "prodia.frx":0D57
      TabIndex        =   12
      Top             =   720
      Width           =   9225
   End
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   240
      TabIndex        =   13
      Top             =   6120
      Width           =   9255
      Begin VB.TextBox Text7 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   7200
         MaxLength       =   20
         TabIndex        =   10
         Text            =   "Text7"
         Top             =   480
         Width           =   735
      End
      Begin VB.TextBox Text3 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   4680
         MaxLength       =   100
         TabIndex        =   7
         Text            =   "Text3"
         Top             =   480
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Height          =   285
         Left            =   240
         MaxLength       =   100
         TabIndex        =   5
         Text            =   "Text1"
         Top             =   480
         Width           =   495
      End
      Begin VB.TextBox Text2 
         Height          =   285
         Left            =   840
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   6
         Text            =   "Text2"
         Top             =   480
         Width           =   3735
      End
      Begin VB.TextBox Text4 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   5520
         MaxLength       =   20
         TabIndex        =   8
         Text            =   "Text4"
         Top             =   480
         Width           =   735
      End
      Begin VB.TextBox Text5 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   6360
         MaxLength       =   20
         TabIndex        =   9
         Text            =   "Text5"
         Top             =   480
         Width           =   735
      End
      Begin VB.TextBox Text6 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   8040
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   11
         Text            =   "Text6"
         Top             =   480
         Width           =   975
      End
      Begin VB.Label Label8 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "4º Turno"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   7200
         TabIndex        =   21
         Top             =   240
         Width           =   615
      End
      Begin VB.Label Label6 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Total"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   8280
         TabIndex        =   19
         Top             =   240
         Width           =   360
      End
      Begin VB.Label Label5 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "3º Turno"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   6360
         TabIndex        =   18
         Top             =   240
         Width           =   615
      End
      Begin VB.Label Label3 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "2º Turno"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   5520
         TabIndex        =   17
         Top             =   240
         Width           =   615
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "1º Turno"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   4680
         TabIndex        =   16
         Top             =   240
         Width           =   615
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Artículo"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   840
         TabIndex        =   15
         Top             =   240
         Width           =   555
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "#"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   480
         TabIndex        =   14
         Top             =   240
         Width           =   105
      End
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   960
      TabIndex        =   0
      ToolTipText     =   "Rango de fechas a mostrar"
      Top             =   240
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
      Caption         =   "Lote Nº"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   2520
      TabIndex        =   22
      Top             =   240
      Width           =   540
   End
   Begin VB.Label Label7 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   360
      TabIndex        =   20
      Top             =   240
      Width           =   450
   End
End
Attribute VB_Name = "ProDiaria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim ProD As Recordset
Dim Sto As Recordset
Dim HiSto As Recordset
Dim StoMP As Recordset
Dim MovMP As Recordset
Dim Lote As Recordset

'-- Nuevas tablas de stock --
Dim StoA As Recordset
Dim MovA As Recordset

Dim qIns As QueryDef
Dim sIns As Recordset
Dim Qry As QueryDef
Dim Snp As Recordset

Dim Permiso As String
Private Sub Limpio()
    DateText1 = Date
    Text8 = ""
    mCols = 8
    mFils = -1
    Erase Matriz
    DBGrid1.Enabled = False
    DBGrid1.Refresh
    LimpioIt
End Sub

Private Sub LimpioIt()
    Text1 = ""
    Text2 = ""
    Text3 = ""
    Text4 = ""
    Text5 = ""
    Text6 = ""
    Text7 = ""
    Text2.Enabled = False
    Text3.Enabled = False
    Text4.Enabled = False
    Text5.Enabled = False
    Text7.Enabled = False
    Text6.Enabled = False
End Sub


Private Sub Sumo()
    If Text3 <> "" Then
        If Not IsNumeric(Text3) Then
            Text3 = ""
            Text3.SetFocus
            Exit Sub
        End If
    End If
    If Text4 <> "" Then
        If Not IsNumeric(Text4) Then
            Text4 = ""
            Text4.SetFocus
            Exit Sub
        End If
    End If
    If Text5 <> "" Then
        If Not IsNumeric(Text5) Then
            Text5 = ""
            Text5.SetFocus
            Exit Sub
        End If
    End If
    If Text7 <> "" Then
        If Not IsNumeric(Text7) Then
            Text7 = ""
            Text7.SetFocus
            Exit Sub
        End If
    End If
    Text6 = Val(Text3) + Val(Text4) + Val(Text5) + Val(Text7)
End Sub

Private Sub Command3D1_Click()
    If InStr(Permiso, "A") = 0 Then
        MsgBox "No tiene autorización para dar de Alta", vbCritical
        Exit Sub
    End If

    If InStr(Permiso, "M") = 0 Then
        MsgBox "No tiene autorización para Modificar", vbCritical
        Exit Sub
    End If
    
    If IsDate(DateText1) Then
        'Contador lotes
        ProD.Index = "Fecha"
        ProD.Seek "=", DateText1
        If ProD.NoMatch Then
            Lote.MoveFirst
            NroL = Lote("Ultimo") + 1
            Lote.Edit
            Lote("Ultimo") = NroL
            Lote.Update
            Text8.Text = NroL
        Else
            Text8.Text = ProD("Lote")
        End If
    
        'Borro los mov. anteriores del lote
        DB.Execute "Delete from STOCK_MP_MOV where LOTE_PROD = " & Text8.Text
        '25/11/04
        DB.Execute "Delete from STOCK_ART_MOV where LOTE_PROD = " & Text8.Text
    
        ProD.Index = "Fecha+Art"
        Sto.Index = "Articulo"
        HiSto.Index = "Fecha+Art"
        StoMP.Index = "Material"
        MovMP.Index = "Mat+Lote"
        
        StoA.Index = "Articulo"
        MovA.Index = "Art+Lote"
        
        Set qIns = DB.QueryDefs("Detalle_Insumos")
        
        'Para cada artículo...
        For i = 0 To mFils - 1
            '... me fijo si ya había producción ese día
            ProD.Seek "=", DateText1, Matriz(1, i)
            If ProD.NoMatch Then
                'No existía. No hay valores anteriores
                Ant = 0
                LoteAnt = 0
                'Lo agrego sólo si tuvo producción
                CantidadProducida = Val(Matriz(7, i))
                If CantidadProducida > 0 Then
                    ProD.AddNew
                    ProD("Fecha") = DateText1
                    ProD("Articulo") = Matriz(1, i)
                    ProD("Cant-T1") = Matriz(3, i)
                    ProD("Cant-T2") = Matriz(4, i)
                    ProD("Cant-T3") = Matriz(5, i)
                    ProD("Cant-T4") = Matriz(6, i)
                    ProD("Lote") = Text8.Text
                    ProD.Update
                    
                    '---- 25/10/04 ---- Mov. de stock ----
                    
                    StoA.Seek "=", Matriz(1, i)
                    If StoA.NoMatch Then
                        StoA.AddNew
                        StoA("Articulo") = Matriz(1, i)
                        StoA("Cantidad") = Matriz(7, i)
                        StoA("Fecha") = DateText1
                        StoA.Update
                    Else
                        StoA.Edit
                        StoA("Cantidad") = StoA("Cantidad") + Val(Matriz(7, i))
                        If DateValue(DateText1) > DateValue(StoA("Fecha")) Then StoA("Fecha") = DateText1
                        StoA.Update
                    End If
                    
                    MovA.AddNew
                    MovA("Articulo") = Matriz(1, i)
                    MovA("Cantidad") = Val(Matriz(7, i))
                    MovA("Fecha") = DateText1
                    MovA("Remito") = 0
                    MovA("Lote_Prod") = Text8.Text
                    MovA("Tipo_mov") = "P"
                    MovA("Sentido") = "E"
                    MovA.Update
                    '-------------------------------------
                    
                    'Traigo insumos para corregir stock
                    'Habría que verificar las unidades!!!!!!!!!!!!!!!!!!!!!!!!
                    qIns!Art = Matriz(1, i)
                    Set sIns = qIns.OpenRecordset(dbOpenSnapshot)
                    If sIns.RecordCount > 0 Then
                        sIns.MoveFirst
                        Do Until sIns.EOF
                            MatUsado = sIns("Cantidad") * CantidadProducida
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
                            'Me fijo si ya se agregó un movimiento para ese insumo,
                            'pero con otro artículo. Si no, lo agrego
                            MovMP.Seek "=", sIns("Material"), Text8.Text
                            If MovMP.NoMatch Then
                                MovMP.AddNew
                                MovMP("Material") = sIns("Material")
                                MovMP("IdUnidad") = sIns("IdUnidad")
                                MovMP("Cantidad") = MatUsado * (-1)
                                If IsDate(DateText1) Then MovMP("Fecha") = DateText1
                                MovMP("Lote_Prod") = Text8.Text
                                MovMP("Tipo_Mov") = "P"  'Producción
                                MovMP("Sentido") = "S"   'Salida
                                MovMP.Update
                            Else
                                MovMP.Edit
                                MovMP("Cantidad") = MovMP("Cantidad") + MatUsado * (-1)
                                MovMP.Update
                            End If
                        
                            sIns.MoveNext
                        Loop
                    End If
                    Set sIns = Nothing
                End If
            Else
                'Ya se le había cargado producción
                'Extraigo valores anteriores
                Ant = Val(ProD("Cant-T1")) + Val(ProD("Cant-T2")) + Val(ProD("Cant-T3")) + Val(ProD("Cant-T4"))
                LoteAnt = ProD("Lote")
                ProD.Edit
                ProD("Cant-T1") = Matriz(3, i)
                ProD("Cant-T2") = Matriz(4, i)
                ProD("Cant-T3") = Matriz(5, i)
                ProD("Cant-T4") = Matriz(6, i)
                ProD.Update
            
                '---- 25/11/04 ---- Mov. de stock ----
                StoA.Seek "=", Matriz(1, i)
                If StoA.NoMatch Then
                    StoA.AddNew
                    StoA("Articulo") = Matriz(1, i)
                    StoA("Cantidad") = Matriz(7, i)
                    StoA("Fecha") = DateText1
                    StoA.Update
                Else
                    StoA.Edit
                    StoA("Cantidad") = StoA("Cantidad") - Ant + Val(Matriz(7, i))
                    If DateValue(DateText1) > DateValue(StoA("Fecha")) Then StoA("Fecha") = DateText1
                    StoA.Update
                End If
                    
                MovA.Seek "=", Matriz(1, i), Text8.Text
                If MovA.NoMatch Then
                    MovA.AddNew
                    MovA("Articulo") = Matriz(1, i)
                    MovA("Cantidad") = Val(Matriz(7, i))
                    MovA("Fecha") = DateText1
                    MovA("Remito") = 0
                    MovA("Lote_Prod") = Text8.Text
                    MovA("Tipo_mov") = "P"
                    MovA("Sentido") = "E"
                    MovA.Update
                Else
                    MovA.Edit
                    MovA("Cantidad") = MovA("Cantidad") - Ant + Val(Matriz(7, i))
                    MovA.Update
                End If
                
                '-------------------------------------
                
                'Actualizo stock de insumos
                CantidadProducida = Val(Matriz(7, i))
                
                qIns!Art = Matriz(1, i)
                Set sIns = qIns.OpenRecordset(dbOpenSnapshot)
                If sIns.RecordCount > 0 Then
                    sIns.MoveFirst
                    Do Until sIns.EOF
                        MatUsado = sIns("Cantidad") * CantidadProducida
                        'Actualizo stock material
                        'Tengo que sumar la produccion anterior (Ant) x la cantidad
                        'y restar la produccion actual (MatUsado)
                        StoMP.Seek "=", sIns("Material")
                        If StoMP.NoMatch Then
                            StoMP.AddNew
                            StoMP("Material") = sIns("Material")
                            StoMP("IdUnidad") = sIns("IdUnidad")
                            C = Ant * sIns("Cantidad") - MatUsado
                            If C < 0 Then C = 0
                            StoMP("Cantidad") = C
                            StoMP("Fecha") = DateText1
                            StoMP.Update
                        Else
                            StoMP.Edit
                            C = StoMP("Cantidad") + (Ant * sIns("Cantidad")) - MatUsado
                            If C < 0 Then C = 0
                            StoMP("Cantidad") = C
                            If DateValue(DateText1) > DateValue(StoMP("Fecha")) Then StoMP("Fecha") = DateText1
                            StoMP.Update
                        End If
                        'Me fijo si ya se agregó un movimiento para ese insumo,
                        'pero con otro artículo. Si no, lo agrego
                        MovMP.Seek "=", sIns("Material"), Text8.Text
                        If MovMP.NoMatch Then
                            MovMP.AddNew
                            MovMP("Material") = sIns("Material")
                            MovMP("IdUnidad") = sIns("IdUnidad")
                            MovMP("Cantidad") = MatUsado * (-1)
                            If IsDate(DateText1) Then MovMP("Fecha") = DateText1
                            MovMP("Lote_Prod") = Text8.Text
                            MovMP("Tipo_Mov") = "P"  'Producción
                            MovMP("Sentido") = "S"   'Salida
                            MovMP.Update
                        Else
                            MovMP.Edit
                            MovMP("Cantidad") = MovMP("Cantidad") + MatUsado * (-1)
                            MovMP.Update
                        End If
                    
                        sIns.MoveNext
                    Loop
                End If
                Set sIns = Nothing
            End If
            '---------------------------------------------
            'Actualizo stock de artículos
            Sto.Seek "=", Matriz(1, i)
            If Sto.NoMatch Then
                Sto.AddNew
                Sto("Articulo") = Val(Matriz(1, i))
                Sto("Stock-Ini") = Val(Matriz(7, i))
                Sto("Stock-Act") = Val(Matriz(7, i))
                Sto.Update
                Hay = Val(Matriz(7, i))
            Else
                Sto.Edit
                'Le resto lo que ya le había sumado
                Hay = Sto("Stock-Act") - Ant + Val(Matriz(7, i))
                If Hay < 0 Then Hay = 0
                Sto("Stock-Act") = Hay
                Sto.Update
            End If
            '------------------------------------
            'Actualizo stock histórico
            HiSto.Seek "=", Date, Matriz(1, i)
            If HiSto.NoMatch Then
                HiSto.AddNew
                HiSto("Fecha") = Date
                HiSto("Articulo") = Matriz(1, i)
                HiSto("Lista") = gListaC
            Else
                HiSto.Edit
            End If
            HiSto("Stock") = Hay
            HiSto.Update
        Next i
        Command3D2_Click
    Else
        BorroFechaL DateText1
        DateText1.SetFocus
    End If
End Sub

Private Sub Command3D2_Click()
    Limpio
    DateText1.SetFocus
End Sub


Private Sub Command3D3_Click()
        If InStr(Permiso, "I") = 0 Then
            MsgBox "No tiene autorización para Imprimir", vbCritical
            Exit Sub
        End If
    
    InfPMes.Show 1
End Sub
Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateText1) Then
            ProD.Index = "Fecha"
            ProD.Seek "=", DateText1
            If ProD.NoMatch Then
                Text8 = 0
            Else
                If ProD("Lote") <> "" Then
                    Text8 = ProD("Lote")
                Else
                    Text8 = ""
                End If
            End If
        
            LlenoGrid
            Text1.SetFocus
        Else
            BorroFechaL DateText1
        End If
    End If
End Sub


Private Sub DBGrid1_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    LeoDatosM ByVal RowBuf, StartLocation, ByVal ReadPriorRows, Matriz, mFils
End Sub


Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Consultar", vbCritical
        Unload Me
    Else
        DateText1.SetFocus
    End If
End Sub

Private Sub Form_Load()
    Set ProD = DB.OpenRecordset("PRODUCCION DIARIA")
    Set Sto = DB.OpenRecordset("STOCKS")
    Set HiSto = DB.OpenRecordset("STOCK HISTORICO")
    Set StoMP = DB.OpenRecordset("STOCK_MP")
    Set MovMP = DB.OpenRecordset("STOCK_MP_MOV")
    Set StoA = DB.OpenRecordset("STOCK_ART")
    Set MovA = DB.OpenRecordset("STOCK_ART_MOV")
    Set Lote = DB.OpenRecordset("CONTADOR LOTES")
    
    Set Impre = IM.OpenRecordset("IMPRESION")
    Limpio
    Permiso = qPermisos(ByVal gbNivel, "PRO05")
End Sub

Sub LlenoGrid()
    Screen.MousePointer = 11
    mCols = 8
    mFils = -1
    Erase Matriz
    Set Snp = Nothing
  
    ProD.Index = "Fecha+Art"
    'Traigo lista de artículos
    xCons = "Lista Articulos"
    Set Qry = DB.QueryDefs(xCons)
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils = Snp.RecordCount
        ReDim Matriz(mCols, mFils)
        For i = 0 To mFils - 1
            Matriz(0, i) = i + 1
            Matriz(1, i) = Snp("Codigo")
            Matriz(2, i) = Snp("Identificacion")
            'Busco producción
            ProD.Seek "=", DateText1, Snp("Codigo")
            If ProD.NoMatch Then
                Matriz(3, i) = 0
                Matriz(4, i) = 0
                Matriz(5, i) = 0
                Matriz(6, i) = 0
            Else
                Matriz(3, i) = IIf(IsNull(ProD("Cant-T1")), 0, ProD("Cant-T1"))
                Matriz(4, i) = IIf(IsNull(ProD("Cant-T2")), 0, ProD("Cant-T2"))
                Matriz(5, i) = IIf(IsNull(ProD("Cant-T3")), 0, ProD("Cant-T3"))
                Matriz(6, i) = IIf(IsNull(ProD("Cant-T4")), 0, ProD("Cant-T4"))
            End If
            Matriz(7, i) = Val(Matriz(3, i)) + Val(Matriz(4, i)) + Val(Matriz(5, i)) + Val(Matriz(6, i))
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

Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Not IsNumeric(Text1) Then
            Text1 = ""
        Else
            If Val(Text1) <= 0 Then
                Text1 = ""
            Else
                X = Val(Text1) - 1
                If X >= mFils Then
                    Text1 = ""
                Else
                    Text2 = Matriz(2, X)
                    If Val(Matriz(3, X)) > 0 Then Text3 = Matriz(3, X)
                    If Val(Matriz(4, X)) > 0 Then Text4 = Matriz(4, X)
                    If Val(Matriz(5, X)) > 0 Then Text5 = Matriz(5, X)
                    If Val(Matriz(6, X)) > 0 Then Text7 = Matriz(6, X)
                    Text6 = Matriz(7, X)
                    Text2.Enabled = True
                    Text3.Enabled = True
                    Text4.Enabled = True
                    Text5.Enabled = True
                    Text7.Enabled = True
                    Text6.Enabled = True
                    Text3.SetFocus
                End If
            End If
        End If
    End If
End Sub


Private Sub Text3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Not IsNumeric(Text3) Then
            Text3 = ""
        Else
            Sumo
            Text4.SetFocus
        End If
    End If
End Sub


Private Sub Text4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Not IsNumeric(Text4) Then
            Text4 = ""
        Else
            Sumo
            Text5.SetFocus
        End If
    End If
End Sub



Private Sub Text5_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Not IsNumeric(Text5) Then
            Text5 = ""
        Else
            Sumo
            Text7.SetFocus
        End If
    End If
End Sub


Private Sub Text7_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Not IsNumeric(Text7) Then
            Text7 = ""
        Else
            Sumo
            '----- Subo línea ------
            X = Val(Text1) - 1
            Matriz(3, X) = Val(Text3)
            Matriz(4, X) = Val(Text4)
            Matriz(5, X) = Val(Text5)
            Matriz(6, X) = Val(Text7)
            Matriz(7, X) = Val(Text6)
            '------------------------
            LimpioIt
            DBGrid1.Refresh
            Text1.SetFocus
        End If
    End If
End Sub


