VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form InfSHis 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Stock histórico"
   ClientHeight    =   2700
   ClientLeft      =   1140
   ClientTop       =   1350
   ClientWidth     =   3585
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
   Icon            =   "InfSHis.frx":0000
   LinkTopic       =   "Form6"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2700
   ScaleWidth      =   3585
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Caption         =   "&Imprimir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   720
      Picture         =   "InfSHis.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1560
      Width           =   975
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
      Height          =   855
      Left            =   1800
      Picture         =   "InfSHis.frx":0E44
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1560
      Width           =   975
   End
   Begin VB.Frame Frame1 
      Height          =   1095
      Left            =   360
      TabIndex        =   1
      Top             =   240
      Width           =   2895
      Begin MSMask.MaskEdBox DateText1 
         Height          =   300
         Left            =   1320
         TabIndex        =   0
         ToolTipText     =   "Rango de fechas a mostrar"
         Top             =   480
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
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "A la fecha :"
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
         Left            =   360
         TabIndex        =   2
         Top             =   480
         Width           =   810
      End
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   0
      Top             =   0
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      DiscardSavedData=   -1  'True
      PrintFileLinesPerPage=   60
      WindowShowRefreshBtn=   -1  'True
   End
End
Attribute VB_Name = "InfSHis"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim qImp As QueryDef
Dim sImp As Recordset
Dim qImp2 As QueryDef
Dim sImp2 As Recordset
Dim Impre As Recordset
Dim StoA As Recordset
Dim StAudit As Recordset

Dim Permiso As String
Private Sub Limpiar()
    BorroFechaL DateText1
End Sub

Private Sub ValidarDatos()
    If Not IsDate(DateText1) Then
        EncontroVal = 1
        BorroFechaL DateText1
        DateText1.SetFocus
        Exit Sub
    End If
End Sub



Private Sub Command3D1_Click()
    If InStr(Permiso, "I") = 0 Then
        MsgBox "No tiene autorización para Imprimir", vbCritical
        Exit Sub
    End If
    '--------------
    EncontroVal = 0
    ValidarDatos
    If EncontroVal = 0 Then Imprimir
End Sub

Private Sub Command3D2_Click()
    Limpiar
    DateText1.SetFocus
End Sub

Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText1 <> "" Then
            If IsDate(DateText1) Then
                Command3D1.SetFocus
            Else
                BorroFechaL DateText1
            End If
        End If
    End If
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
    Limpiar
    Set StoA = DB.OpenRecordset("Stock_Art")
        StoA.Index = "Articulo"
        
    Set StAudit = DB.OpenRecordset("Stock_Real_20090630")
        StAudit.Index = "Articulo"
        
    Permiso = qPermisos(ByVal gbNivel, "PRO09")
End Sub

Private Sub Imprimir()
    If DateValue(DateText1.Text) < DateValue("30/06/2010") Then
        MsgBox "No es posible informar stock previo al 30/06/2010", vbCritical
        Exit Sub
    End If
    
    
    IM.Execute "Delete * from IMPRESION"
    
    Set Impre = IM.OpenRecordset("Impresion")
         
'       Se toma como stock inicial el del 30/06/10
'       y luego se regeneran
'       movimientos posteriores a esa fecha hasta la fecha actual
'       Se incluyen todos los Movimientos (Producciones, Ajustes, Remitos, Obras, Roturas, Ensayos y Devoluciones)

        Set qImp = DB.QueryDefs("Lista Artic x Tipo")
        qImp!tip = "*"
        Set sImp = qImp.OpenRecordset(dbOpenSnapshot)
        If sImp.RecordCount > 0 Then
            'Recorro el listado de artículos
            sImp.MoveFirst
            Do Until sImp.EOF
            
                'Para cada artículo busco el stock al 30/06/10
                StAudit.Seek "=", sImp("Codigo")
                If StAudit.NoMatch Then
                    UltimoStock = 0
                    Produccion = 0
                    Ventas = 0
                    TAjustes = 0
                    Roturas = 0
                    Devoluciones = 0
                    Ensayos = 0
                    RObras = 0
                    UltimaFecha = "30/06/10"
                Else
                    UltimoStock = StAudit("Cantidad")
                    Produccion = 0
                    Ventas = 0
                    TAjustes = 0
                    Roturas = 0
                    Devoluciones = 0
                    Ensayos = 0
                    RObras = 0
                    UltimaFecha = StAudit("Fecha")
                End If
                
                If DateValue(DateText1.Text) > DateValue("30/06/2010") Then
                    'Le sumo lo producido y las devoluciones
                    'Le resto los remitos por obra, las ventas, las roturas, los ensayos
                    'y le agrego los ajustes (+/-)
                
                    'Tipos MOV
                    'A (E/S)    Ajuste
                    'B (E/S)    Baja por rotura (Corregir xq hay E. Deben ser S)
                    'D (E)      Devolución
                    'E (S)      Baja por ensayo
                    'O (S)      Remito por Obra
                    'P (E)      Producción
                    'R (S)      Remito por Ventas

                    Set qImp2 = DB.QueryDefs("Stock_Art_Hist")
                    qImp2!Art = sImp("Codigo")
                    qImp2!Fec1 = UltimaFecha
                    qImp2!Fec2 = DateText1.Text
                    qImp2!Mov = "P"
                    Set sImp2 = qImp2.OpenRecordset(dbOpenSnapshot)
                    If sImp2.RecordCount > 0 Then
                        sImp2.MoveFirst
                        If sImp2("SumaDeCantidad") <> "" Then
                            Produccion = sImp2("SumaDeCantidad")
                        Else
                            Produccion = 0
                        End If
                    End If
                    Set qImp2 = Nothing
                    Set sImp2 = Nothing

                    Set qImp2 = DB.QueryDefs("Stock_Art_Hist")
                    qImp2!Art = sImp("Codigo")
                    qImp2!Fec1 = UltimaFecha
                    qImp2!Fec2 = DateText1.Text
                    qImp2!Mov = "R"
                    Set sImp2 = qImp2.OpenRecordset(dbOpenSnapshot)
                    If sImp2.RecordCount > 0 Then
                        sImp2.MoveFirst
                        If sImp2("SumaDeCantidad") <> "" Then
                            Ventas = Abs(sImp2("SumaDeCantidad"))
                        Else
                            Ventas = 0
                        End If
                    End If
                    Set qImp2 = Nothing
                    Set sImp2 = Nothing
                
                    Set qImp2 = DB.QueryDefs("Stock_Art_Hist")
                    qImp2!Art = sImp("Codigo")
                    qImp2!Fec1 = UltimaFecha
                    qImp2!Fec2 = DateText1.Text
                    qImp2!Mov = "B"
                    Set sImp2 = qImp2.OpenRecordset(dbOpenSnapshot)
                    If sImp2.RecordCount > 0 Then
                        sImp2.MoveFirst
                        If sImp2("SumaDeCantidad") <> "" Then
                            Roturas = Abs(sImp2("SumaDeCantidad"))
                        Else
                            Roturas = 0
                        End If
                    End If
                    Set qImp2 = Nothing
                    Set sImp2 = Nothing
                    
                    Set qImp2 = DB.QueryDefs("Stock_Art_Hist")
                    qImp2!Art = sImp("Codigo")
                    qImp2!Fec1 = UltimaFecha
                    qImp2!Fec2 = DateText1.Text
                    qImp2!Mov = "D"
                    Set sImp2 = qImp2.OpenRecordset(dbOpenSnapshot)
                    If sImp2.RecordCount > 0 Then
                        sImp2.MoveFirst
                        If sImp2("SumaDeCantidad") <> "" Then
                            Devoluciones = sImp2("SumaDeCantidad")
                        Else
                            Devoluciones = 0
                        End If
                    End If
                    Set qImp2 = Nothing
                    Set sImp2 = Nothing
                
                    Set qImp2 = DB.QueryDefs("Stock_Art_Hist")
                    qImp2!Art = sImp("Codigo")
                    qImp2!Fec1 = UltimaFecha
                    qImp2!Fec2 = DateText1.Text
                    qImp2!Mov = "E"
                    Set sImp2 = qImp2.OpenRecordset(dbOpenSnapshot)
                    If sImp2.RecordCount > 0 Then
                        sImp2.MoveFirst
                        If sImp2("SumaDeCantidad") <> "" Then
                            Ensayos = Abs(sImp2("SumaDeCantidad"))
                        Else
                            Ensayos = 0
                        End If
                    End If
                    Set qImp2 = Nothing
                    Set sImp2 = Nothing
                
                    Set qImp2 = DB.QueryDefs("Stock_Art_Hist")
                    qImp2!Art = sImp("Codigo")
                    qImp2!Fec1 = UltimaFecha
                    qImp2!Fec2 = DateText1.Text
                    qImp2!Mov = "O"
                    Set sImp2 = qImp2.OpenRecordset(dbOpenSnapshot)
                    If sImp2.RecordCount > 0 Then
                        sImp2.MoveFirst
                        If sImp2("SumaDeCantidad") <> "" Then
                            RObras = Abs(sImp2("SumaDeCantidad"))
                        Else
                            RObras = 0
                        End If
                    End If
                    Set qImp2 = Nothing
                    Set sImp2 = Nothing
                
                    Set qImp2 = DB.QueryDefs("Stock_Art_Hist")
                    qImp2!Art = sImp("Codigo")
                    qImp2!Fec1 = UltimaFecha
                    qImp2!Fec2 = DateText1.Text
                    qImp2!Mov = "A"
                    Set sImp2 = qImp2.OpenRecordset(dbOpenSnapshot)
                    If sImp2.RecordCount > 0 Then
                        sImp2.MoveFirst
                        If sImp2("SumaDeCantidad") <> "" Then
                            TAjustes = sImp2("SumaDeCantidad")
                        Else
                            TAjustes = 0
                        End If
                    End If
                    Set qImp2 = Nothing
                    Set sImp2 = Nothing
                End If
                
                'Calculo stock a la fecha indicada
                Stock = UltimoStock + Produccion - Ventas + TAjustes - Roturas + Devoluciones - Ensayos - RObras
                        
                If Stock <> 0 Then
                    Impre.AddNew
                    Impre(0) = DateText1
                    Impre(1) = sImp("Identificacion")
                    Impre(2) = sImp("Articulos.Descripcion")
                    Impre(5) = Stock
                    Impre(8) = sImp("Tipos de Articulo.Descripcion")
                    Impre.Update
                End If
                
                sImp.MoveNext
            Loop
        Listado "InfSHis", CrystalReport1
    End If
End Sub

