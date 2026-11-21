VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form LCostos 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Lista de costos de artículos"
   ClientHeight    =   7200
   ClientLeft      =   510
   ClientTop       =   420
   ClientWidth     =   11010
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
   HelpContextID   =   140
   Icon            =   "LCostos.frx":0000
   LinkTopic       =   "Form3"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7200
   ScaleWidth      =   11010
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdPrint 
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
      Height          =   495
      Left            =   9720
      Picture         =   "LCostos.frx":058A
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Imprimir"
      Top             =   360
      Width           =   690
   End
   Begin VB.CommandButton Command3D2 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   9000
      Picture         =   "LCostos.frx":0F8C
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Cancelar las modificaciones"
      Top             =   360
      Width           =   690
   End
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   8280
      Picture         =   "LCostos.frx":1296
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Guardar los cambios"
      Top             =   360
      Width           =   690
   End
   Begin VB.CheckBox Check1 
      Alignment       =   1  'Right Justify
      Caption         =   "Activa"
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
      Left            =   7200
      TabIndex        =   3
      Top             =   480
      Width           =   910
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
      Left            =   1080
      Sorted          =   -1  'True
      TabIndex        =   0
      Text            =   "Combo1"
      Top             =   240
      Width           =   4095
   End
   Begin VB.TextBox Text5 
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
      Left            =   1080
      MaxLength       =   50
      TabIndex        =   1
      Text            =   "Text5"
      Top             =   600
      Width           =   4095
   End
   Begin VB.Frame Frame2 
      Height          =   900
      Left            =   240
      TabIndex        =   13
      Top             =   6000
      Width           =   10455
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
         Left            =   840
         MaxLength       =   100
         TabIndex        =   9
         Text            =   "Text4"
         Top             =   360
         Width           =   6735
      End
      Begin VB.TextBox Text3 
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
         Left            =   240
         MaxLength       =   100
         TabIndex        =   8
         Text            =   "Text3"
         Top             =   360
         Width           =   495
      End
      Begin VB.CommandButton OKBut 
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
         Height          =   495
         Left            =   9000
         Picture         =   "LCostos.frx":1317
         Style           =   1  'Graphical
         TabIndex        =   11
         ToolTipText     =   "Agrega el nuevo artículo"
         Top             =   240
         Width           =   570
      End
      Begin VB.CommandButton CancelBut 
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
         Height          =   495
         Left            =   9600
         Picture         =   "LCostos.frx":18A1
         Style           =   1  'Graphical
         TabIndex        =   12
         ToolTipText     =   "Descarta el nuevo artículo"
         Top             =   240
         Width           =   570
      End
      Begin VB.TextBox Text1 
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
         Left            =   7800
         MaxLength       =   50
         TabIndex        =   10
         Text            =   "0"
         Top             =   360
         Width           =   945
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "#"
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
         Left            =   480
         TabIndex        =   16
         Top             =   120
         Width           =   105
      End
      Begin VB.Label Label15 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Costo"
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
         Left            =   8040
         TabIndex        =   15
         Top             =   120
         Width           =   405
      End
      Begin VB.Label Label13 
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
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   960
         TabIndex        =   14
         Top             =   120
         Width           =   555
      End
   End
   Begin MSDBGrid.DBGrid DBGrid1 
      Height          =   4695
      Left            =   240
      OleObjectBlob   =   "LCostos.frx":1E2B
      TabIndex        =   7
      ToolTipText     =   "Detalle de artículos"
      Top             =   1200
      Width           =   10455
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   6000
      TabIndex        =   2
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
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   0
      Top             =   840
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
      WindowShowRefreshBtn=   -1  'True
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha"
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
      Left            =   5400
      TabIndex        =   19
      Top             =   480
      Width           =   450
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Código"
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
      Left            =   360
      TabIndex        =   18
      Top             =   240
      Width           =   495
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Nombre"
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
      TabIndex        =   17
      Top             =   600
      Width           =   555
   End
End
Attribute VB_Name = "LCostos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Cont As Recordset
Dim Artic As Recordset
Dim Tabla As Recordset
Dim TabIt As Recordset

Dim Qry As QueryDef
Dim Snp As Recordset
Dim Impre As Recordset
Dim qImp As QueryDef
Dim sImp As Recordset

Dim Permiso As String

Private Sub CalcularCostosNuevo()
    Screen.MousePointer = 11
        
    mCols = 6
    mFils = -1
    Erase Matriz
        
    'Traigo la lista completa de artículos (x si no está calculado el costo de alguno)
    xCons = "Lista_Articulos_Costo"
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
            Matriz(3, i) = Snp("Descripcion")
            Matriz(4, i) = IIf(IsNull(Snp("Valor_Final_Base")), 0, Round(Snp("Valor_Final_Base"), 3))
            Matriz(5, i) = 0
            If i < mFils - 1 Then Snp.MoveNext
        Next i
        
    End If
    Set Qry = Nothing
    Set Snp = Nothing
        
    DBGrid1.Enabled = True
    DBGrid1.Refresh
    Screen.MousePointer = 0

End Sub

Private Sub CalcularCostosReNuevo()
    IM.Execute "Delete * from IMPRESION"
    IM.Execute "Delete * from IMPRESION2"
    IM.Execute "Delete * from IMPRESION3"
        
    'Traigo la lista completa de artículos (x si no está calculado el costo de alguno)
    Set tbLC = IM.OpenRecordset("IMPRESION3")
    xCons = "Lista Articulos"
    Set Qry = DB.QueryDefs(xCons)
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveFirst
        Do Until Snp.EOF
            tbLC.AddNew
            tbLC(0) = Snp("Codigo")
            tbLC(1) = Snp("Identificacion")
            tbLC(2) = Snp("Descripcion")
            tbLC.Update
            Snp.MoveNext
        Loop
    End If
    Set Qry = Nothing
    Set Snp = Nothing
        
    'Traigo los costos calculados x el otro sistema
    Set tbImp = IM.OpenRecordset("IMPRESION2")
    xCons = "Articulos_Costo_Nuevo"
    Set Qry = DB.QueryDefs(xCons)
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveFirst
        Do Until Snp.EOF
            tbImp.AddNew
            tbImp("0") = Snp("Articulos_Tipos.Descripcion")
            tbImp("1") = Snp("Identificacion")
            tbImp("2") = Snp("Materiales.Descripcion")
            tbImp("1n") = Snp("Cantidad")
            tbImp("2n") = Snp("Pcio_Unit")
            tbImp("10") = Snp("Codigo")
            
            
            Canti = APunto(Snp("Cantidad"), gbSepDec)
            PU = APunto(Snp("Pcio_Unit"), gbSepDec)
            'Canti = CDbl(Snp("Cantidad"))
            'PU = CDbl(Snp("Pcio_Unit"))
            
            
            Select Case Snp("IdTipo_Articulo")
            Case 1      'Columnas
'                tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                tbImp("5") = Canti & " * " & PU
            Case 2      'Cenefas
                If Snp("Formula_Pcio_Cenefas") <> "" Then
                    FormOrig = Snp("Formula_Pcio_Cenefas")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))


                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        tbImp("5") = Canti & " * " & PU
                    End If
                Else
                    'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    tbImp("5") = Canti & " * " & PU
                End If
            Case 3      'Crucetas
                If Snp("Formula_Pcio_CrucRet") <> "" Then
                    FormOrig = Snp("Formula_Pcio_CrucRet")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        tbImp("5") = Canti & " * " & PU
                    End If
                
                Else
                    'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    tbImp("5") = Canti & " * " & PU
                End If
            Case 4      'Ménsulas
                If Snp("Formula_Pcio_Mensulas") <> "" Then
                    FormOrig = Snp("Formula_Pcio_Mensulas")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        tbImp("5") = Canti & " * " & PU
                    End If
                
                Else
                    'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    tbImp("5") = Canti & " * " & PU
                End If
            Case 5      'Módulos
                'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                tbImp("5") = Canti & " * " & PU
            Case 6      'Tapas Módulos
                If Snp("Formula_Pcio_TapaMod") <> "" Then
                    FormOrig = Snp("Formula_Pcio_TapaMod")
                    FormDest = FormOrig

                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        tbImp("5") = Canti & " * " & PU
                    End If
                Else
                    'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    tbImp("5") = Canti & " * " & PU
                End If
            Case 7      'Vínculos
                If Snp("Formula_Pcio_Vinculos") <> "" Then
                    FormOrig = Snp("Formula_Pcio_Vinculos")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        tbImp("5") = Canti & " * " & PU
                    End If
                
                Else
                    'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    tbImp("5") = Canti & " * " & PU
                End If
            Case 8      'Anclajes
            
                If Snp("Formula_Pcio_ANCLAJES") <> "" Then
                    FormOrig = Snp("Formula_Pcio_ANCLAJES")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        tbImp("5") = Canti & " * " & PU
                    End If
                Else
                    'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    tbImp("5") = Canti & " * " & PU
                End If
            
            Case 9      'Bases
                If Snp("Formula_Pcio_BASES") <> "" Then
                    FormOrig = Snp("Formula_Pcio_BASES")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        tbImp("5") = Canti & " * " & PU
                    End If
                Else
                    'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    tbImp("5") = Canti & " * " & PU
                End If
            Case 10     'Barrales
                'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                tbImp("5") = Canti & " * " & PU
            Case 11     'Dados
                If Snp("Formula_Pcio_Dados") <> "" Then
                    FormOrig = Snp("Formula_Pcio_Dados")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        tbImp("5") = Canti & " * " & PU
                    End If
                Else
                    'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    tbImp("5") = Canti & " * " & PU
                End If
            Case 12     'Lajas
                If Snp("Formula_Pcio_LAJAS") <> "" Then
                    FormOrig = Snp("Formula_Pcio_lAJAS")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        tbImp("5") = Canti & " * " & PU
                    End If
                Else
                    'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    tbImp("5") = Canti & " * " & PU
                End If
            Case 13     'Mojones
                If Snp("Formula_Pcio_MOJONES") <> "" Then
                    FormOrig = Snp("Formula_Pcio_MOJONES")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        tbImp("5") = Canti & " * " & PU
                    End If
                Else
                    'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    tbImp("5") = Canti & " * " & PU
                End If
            Case 14     'Postes
                If Snp("Formula_Pcio_POSTES") <> "" Then
                    FormOrig = Snp("Formula_Pcio_POSTES")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        tbImp("5") = Canti & " * " & PU
                    End If
                Else
                    'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    tbImp("5") = Canti & " * " & PU
                End If
            Case 15     'Pilares
                If Snp("Formula_Pcio_PILARES") <> "" Then
                    FormOrig = Snp("Formula_Pcio_PILARES")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        tbImp("5") = Canti & " * " & PU
                    End If
                Else
                    'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    tbImp("5") = Canti & " * " & PU
                End If
            Case 16     'Perfiles
                If Snp("Formula_Pcio_PERFIL") <> "" Then
                    FormOrig = Snp("Formula_Pcio_PERFIL")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        tbImp("5") = Canti & " * " & PU
                    End If
                Else
                    'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    tbImp("5") = Canti & " * " & PU
                End If
            Case 17     'Plataformas
                If Snp("Formula_Pcio_Plataf") <> "" Then
                    FormOrig = Snp("Formula_Pcio_Plataf")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        tbImp("5") = Canti & " * " & PU
                    End If
                Else
                    'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    tbImp("5") = Canti & " * " & PU
                End If
            Case 18     'Vigas
                If Snp("Formula_Pcio_VIGAS") <> "" Then
                    FormOrig = Snp("Formula_Pcio_VIGAS")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        tbImp("5") = Canti & " * " & PU
                    End If
                Else
                    'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    tbImp("5") = Canti & " * " & PU
                End If
                
            Case 19     'Vigas puente
                If Snp("Formula_Pcio_VIGASPTE") <> "" Then
                    FormOrig = Snp("Formula_Pcio_VIGASPTE")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        tbImp("5") = Canti & " * " & PU
                    End If
                Else
                    'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    tbImp("5") = Canti & " * " & PU
                End If
                
                
            Case 21      'Columnas Doble T
                'tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                tbImp("5") = Canti & " * " & PU
                
            '--- 26/03/11 Agrego Hº Elaborado ----
                
            Case 20
                tbImp("5") = Canti & " * " & PU
                
            '-------------------------------------
            
            
            End Select
            'tbImp(5) = APunto(tbImp(5), gbSepDec)
            
            Fd = tbImp("5")
        
            On Error Resume Next
            If Not IsNull(Fd) Then
                Set r = DB.OpenRecordset("Select " & Fd & " as Rdo from Materiales")
                If r.RecordCount > 0 Then
                    r.MoveFirst
                    tbImp("4n") = (Round(r("Rdo"), 3))
                Else
                    tbImp("4n") = 0
                End If
            Else
                tbImp("4n") = 0
            End If
            Set r = Nothing
                
            tbImp("5n") = (Snp("GGrales_xUni_Porc_Base"))
            tbImp("6n") = (Snp("Impuestos_Porc_Base"))
            tbImp("7n") = (Snp("Amort_xUni_Porc_Base"))
            tbImp("8n") = (Snp("Imprevistos_Porc_Base"))
            tbImp("9n") = (Snp("Beneficio_Porc_Base"))
            tbImp("10n") = (Snp("Flete_Base"))
            tbImp.Update
            Snp.MoveNext
        Loop
    End If

    On Error GoTo 0
    
    'Combino la lista de artículos con sus costos calculados
    mCols = 6
    mFils = -1
    Erase Matriz
    
    xSQL = "SELECT Impresion3.[0] AS Cod, Impresion3.[1] AS Iden, Impresion3.[2] AS Descrip, " _
            & "Sum(Impresion2.[4n]) AS Costo, First(Impresion2.[5n]) AS GGxU, First(Impresion2.[6n]) AS Impu, " _
            & "First(Impresion2.[7n]) AS AxU, First(Impresion2.[8n]) AS Impr, First(Impresion2.[9n]) AS Bene, " _
            & "First(Impresion2.[10n]) AS Flet, [Costo]*[GGxU]/100 AS GGrales, [Costo]*[Impu]/100 AS Impuestos, " _
            & "[Costo]*[AxU]/100 AS Amort, " _
            & "ROUND([Costo]+[GGrales]+[Impuestos]+[Amort],3) AS CostoT, " _
            & "[CostoT]*[Impr]/100 AS Imprev, " _
            & "[CostoT]*[Bene]/100 AS Benefic, " _
            & "ROUND([CostoT]+[Imprev]+[Benefic]+[Flet],3) AS CostoFinal " _
            & "FROM Impresion3 LEFT JOIN Impresion2 ON Impresion3.[0] = Impresion2.[10] " _
            & "GROUP BY Impresion3.[0], Impresion3.[1], Impresion3.[2] " _
            & "ORDER BY Impresion3.[1]"

    Set Costos = IM.OpenRecordset(xSQL)
    If Costos.RecordCount > 0 Then
        Costos.MoveLast: Costos.MoveFirst
        mFils = Costos.RecordCount
        ReDim Matriz(mCols, mFils)
        For i = 0 To mFils - 1
            Matriz(0, i) = i + 1
            Matriz(1, i) = Costos("Cod")
            Matriz(2, i) = Costos("Iden")
            Matriz(3, i) = Costos("Descrip")
            Matriz(4, i) = IIf(IsNull(Costos("CostoFinal")), 0, Round(Costos("CostoFinal"), 3))
            Matriz(5, i) = 0
            If i < mFils - 1 Then Costos.MoveNext
        Next i
    End If
    DBGrid1.Enabled = True
    DBGrid1.Refresh
    Screen.MousePointer = 0
End Sub

Function Round(Rdo, Nro)
    'esto es solo x vb5
        Round = Rdo
End Function
Private Sub Grabo()
    If Combo1 = "(nuevo)" Then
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
    
    
    If Combo1.Text = "(nuevo)" Then
        Cont.MoveFirst
        Prox = Cont("Ultimo") + 1
        Cont.Edit
        Cont("Ultimo") = Prox
        Cont.Update
        '-----------
        Tabla.AddNew '<<<
        Tabla("Codigo") = Prox
        Cod = Prox
    Else
        Cod = Combo1.Tag
        Tabla.Index = "CODIGO" '<<<
        Tabla.Seek "=", Combo1.Tag '<<<
        If Not Tabla.NoMatch Then Tabla.Edit      '<<<
    End If
    Tabla("DESCRIPCION") = Trim(Text5) '<<<
    Tabla("FECHA") = DateText1
    Tabla("ACTIVA") = "N"
    Tabla.Update
    '---------------------------
    'Verifico estado
    If Check1.Value = 1 Then
        r = MsgBox("¿Confirma la lista como Activa?", vbYesNo)
        If r = 6 Then
            DB.Execute "Update COSTOS set ACTIVA = 'N' where CODIGO <> " & Cod
            DB.Execute "Update COSTOS set ACTIVA = 'S' where CODIGO = " & Cod
            gListaC = Cod
            For i = 0 To mFils - 1
                Artic.Seek "=", Matriz(1, i)
                If Not Artic.NoMatch Then
                    Artic.Edit
                    Artic("Costo") = CDbl(Matriz(4, i))
                    Artic("Lista-Act") = Cod
                    Artic.Update
                End If
            Next i
        End If
    End If

    '-------  Items  ------------
    DB.Execute "Delete * from [COSTOS ITEMS] where LISTA = " & Cod
    For i = 0 To mFils - 1
        TabIt.AddNew
        TabIt("Lista") = Cod
        TabIt("Articulo") = Val(Matriz(1, i))
        TabIt("Costo") = CDbl(Matriz(4, i))
        TabIt.Update
    Next i

    Tabla.Index = "Activa"
    Tabla.Seek "=", "S"
    If Tabla.NoMatch Then MsgBox "¡No hay ninguna lista marcada como activa!", vbExclamation

    Command3D2_Click
End Sub


Private Sub LlenarActiva()
    Tabla.Index = "Activa"
    Tabla.Seek "=", "S"
    If Tabla.NoMatch Then
        MsgBox "¡No hay ninguna lista marcada como activa!", vbExclamation
        LlenarVacia
        Exit Sub
    Else
        Screen.MousePointer = 11
        mCols = 6
        mFils = -1
        Erase Matriz
        Set Snp = Nothing
        xCons = "Lista Costos"
        Set Qry = DB.QueryDefs(xCons)
        Qry!Lis = Tabla("Codigo")
        Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
        If Snp.RecordCount > 0 Then
            Snp.MoveLast: Snp.MoveFirst
            mFils = Snp.RecordCount
            ReDim Matriz(mCols, mFils)
            For i = 0 To mFils - 1
                Matriz(0, i) = i + 1
                Matriz(1, i) = Snp("Codigo")
                Matriz(2, i) = Snp("Identificacion")
                Matriz(3, i) = Snp("Descripcion")
                Matriz(4, i) = IIf(IsNull(Snp("Costo")), "0.00", Format(Snp("Costo"), "Fixed"))
                Matriz(5, i) = Snp("Lista")
                If i < mFils - 1 Then Snp.MoveNext
            Next i
        End If
        DBGrid1.Enabled = True
        DBGrid1.Refresh
        Screen.MousePointer = 0
    End If
End Sub

Private Sub TraigoDatos()
    Combo1.Enabled = False
    Command3D1.Enabled = True
    cmdPrint.Enabled = True
    '-------------------------------------------------------
    'Traer Campos <<<
    Tabla.Index = "Codigo"
    Tabla.Seek "=", Combo1.Tag
    If Not Tabla.NoMatch Then
        If Tabla("DESCRIPCION") <> "" Then Text5 = Tabla("DESCRIPCION")
        If IsDate(Tabla("FECHA")) Then DateText1 = Tabla("FECHA")
        If Tabla("ACTIVA") = "S" Then
            Check1.Value = 1
        Else
            Check1.Value = 0
        End If
        LlenoGrid
    End If
End Sub


Private Sub ApagoFrame()
    Text3 = ""
    Text4 = ""
    Text1 = ""
    Text4.Enabled = False
    Text1.Enabled = False
    OKBut.Enabled = False
    CancelBut.Enabled = False
End Sub

Private Sub LlenarVacia()
    Screen.MousePointer = 11
    mCols = 6
    mFils = -1
    Erase Matriz
    Set Snp = Nothing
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
            Matriz(3, i) = Snp("Descripcion")
            Matriz(4, i) = "0.00"
            Matriz(5, i) = 0
            If i < mFils - 1 Then Snp.MoveNext
        Next i
    End If
    DBGrid1.Enabled = True
    DBGrid1.Refresh
    Screen.MousePointer = 0
End Sub
Private Sub LlenoGrid()
    Screen.MousePointer = 11
    mCols = 6
    mFils = -1
    Erase Matriz
    Set Snp = Nothing
    xCons = "Lista Costos"
    Set Qry = DB.QueryDefs(xCons)
    Qry!Lis = Combo1.Tag
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils = Snp.RecordCount
        ReDim Matriz(mCols, mFils)
        For i = 0 To mFils - 1
            Matriz(0, i) = i + 1
            Matriz(1, i) = Snp("Codigo")
            Matriz(2, i) = Snp("Identificacion")
            Matriz(3, i) = Snp("Descripcion")
            Matriz(4, i) = IIf(IsNull(Snp("Costo")), "0.00", Format(Snp("Costo"), "Fixed"))
            Matriz(5, i) = Snp("Lista")
            If i < mFils - 1 Then Snp.MoveNext
        Next i
    End If
    DBGrid1.Enabled = True
    DBGrid1.Refresh
    Screen.MousePointer = 0
End Sub


Private Sub PrendoFrame()
    Text4 = ""
    Text1 = ""
    Text4.Enabled = True
    Text1.Enabled = True
    OKBut.Enabled = True
    CancelBut.Enabled = True
End Sub

Private Sub ValidoDatos()
    If Text5.Text = "" Then
        EncontroVal = 1
        Text5.SetFocus
        Exit Sub
    Else
        Tabla.Index = "DESCRIPCION"       '<<<
        Tabla.Seek "=", Trim(Text5.Text)  '<<<
        If Not Tabla.NoMatch Then         '<<<
            If Combo1.Text = "(nuevo)" Then
                EncontroVal = 1
                Text5.Text = ""
                Text5.SetFocus
                Exit Sub
            Else
                If Trim(Tabla("CODIGO")) <> Trim(Combo1.Tag) Then '<<<
                    EncontroVal = 1
                    Text5.Text = ""
                    Text5.SetFocus
                    Exit Sub
                End If
            End If
        End If
        If Not IsDate(DateText1) Then
            EncontroVal = 1
            BorroFechaL DateText1
            DateText1.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub ValidoItem()
    If Not IsNumeric(Text1) Then
        Text1.SetFocus
        EncontroVal = 1
        Exit Sub
    End If
End Sub


Private Sub CancelBut_Click()
    ApagoFrame
    Text3.SetFocus
End Sub


Private Sub Check1_Click()
    Text3.SetFocus
End Sub

Private Sub cmdPrint_Click()
    If InStr(Permiso, "I") = 0 Then
        MsgBox "No tiene autorización para Imprimir", vbCritical
        Exit Sub
    End If
    
    If Combo1.Tag = "" Then Exit Sub
    IM.Execute "Delete * from IMPRESION"
    
    Set qImp = DB.QueryDefs("Lista Costos")
    qImp!Lis = Combo1.Tag
    Set sImp = qImp.OpenRecordset(dbOpenSnapshot)
    If sImp.RecordCount > 0 Then
        sImp.MoveFirst
        Do Until sImp.EOF
            Impre.AddNew
            Impre(0) = Combo1.Text
            Impre(1) = sImp("Identificacion")
            Impre(2) = sImp("Descripcion")
            Impre(3) = IIf(IsNull(sImp("Costo")), "0.00", APunto(sImp("Costo"), gbSepDec))
            Impre.Update
            sImp.MoveNext
        Loop
        Listado "InfCosto", CrystalReport1
    End If
End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo1.Text = "" Then
            Alta
            
            r0 = MsgBox("¿Desea calcular los costos del Sistema de Costos?", vbYesNo)
            If r0 = 6 Then
                'CalcularCostos
                CalcularCostosReNuevo
            Else
                r = MsgBox("¿Desea traer los costos de la lista activa?", vbYesNo)
                If r = 6 Then   'Yes
                    LlenarActiva
                Else
                    LlenarVacia
                End If
            End If
            Exit Sub
        End If
        BCombo Me, Combo1, "Costos", "DESCRIPCION", "CODIGO", 2, "", Tabla
        If Combo1.Tag <> "" Then
            TraigoDatos
            Command3D2.SetFocus
        End If
    End If
End Sub


Private Sub Command3D2_Click()
    Limpio
    Combo1.SetFocus
End Sub

Private Sub Command3D1_Click()
    EncontroVal = 0
    ValidoDatos
    If EncontroVal = 0 Then Grabo
End Sub


Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateText1) Then
            Check1.SetFocus
        Else
            BorroFechaL DateText1
        End If
    End If
End Sub


Private Sub DBGrid1_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
'    If ColIndex = 3 Then
'        If Not IsNumeric(DBGrid1.Columns(3).Value) Then
'            Cancel = True
'            MsgBox "Debe ingresar un valor numérico"
'        End If
'    End If
'    If ColIndex = 4 Then
'        If Not IsNumeric(DBGrid1.Columns(4).Value) Then
'            Cancel = True
'            MsgBox "Debe ingresar un valor numérico"
'        End If
'    End If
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
    Else
        Combo1.SetFocus
    End If
End Sub


Private Sub CalcularCostos()
    Screen.MousePointer = 11
    
    IM.Execute "Delete * from IMPRESION"
    IM.Execute "Delete * from IMPRESION2"
    IM.Execute "Delete * from IMPRESION3"
        
    'Traigo la lista completa de artículos (x si no está calculado el costo de alguno)
    Set tbLC = IM.OpenRecordset("IMPRESION3")
    xCons = "Lista Articulos"
    Set Qry = DB.QueryDefs(xCons)
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveFirst
        Do Until Snp.EOF
            tbLC.AddNew
            tbLC(0) = Snp("Codigo")
            tbLC(1) = Snp("Identificacion")
            tbLC(2) = Snp("Descripcion")
            tbLC.Update
            Snp.MoveNext
        Loop
    End If
    Set Qry = Nothing
    Set Snp = Nothing
        
    'Traigo los costos calculados x el otro sistema
    Set tbImp = IM.OpenRecordset("IMPRESION2")
    xCons = "Articulos_Costo"
    Set Qry = DB.QueryDefs(xCons)
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveFirst
        Do Until Snp.EOF
            tbImp.AddNew
            tbImp("0") = Snp("Articulos_Tipos.Descripcion")
            tbImp("1") = Snp("Identificacion")
            tbImp("2") = Snp("Materiales.Descripcion")
            tbImp("1n") = Snp("Cantidad")
            tbImp("2n") = Snp("Pcio_Unit")
            tbImp("10") = Snp("Codigo")
            
            
            Canti = APunto(Snp("Cantidad"), gbSepDec)
            PU = APunto(Snp("Pcio_Unit"), gbSepDec)
            'Canti = CDbl(Snp("Cantidad"))
            'PU = CDbl(Snp("Pcio_Unit"))
            
            
            Select Case Snp("IdTipo_Articulo")
            Case 1      'Columnas
                tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
            Case 2      'Cenefas
                If Snp("Formula_Pcio_Cenefas") <> "" Then
                    FormOrig = Snp("Formula_Pcio_Cenefas")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))


                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                Else
                    tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                End If
            Case 3      'Crucetas
                If Snp("Formula_Pcio_CrucRet") <> "" Then
                    FormOrig = Snp("Formula_Pcio_CrucRet")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                
                Else
                    tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                End If
            Case 4      'Ménsulas
                If Snp("Formula_Pcio_Mensulas") <> "" Then
                    FormOrig = Snp("Formula_Pcio_Mensulas")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                
                Else
                    tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                End If
            Case 5      'Módulos
                tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
            Case 6      'Tapas Módulos
                If Snp("Formula_Pcio_TapaMod") <> "" Then
                    FormOrig = Snp("Formula_Pcio_TapaMod")
                    FormDest = FormOrig

                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                Else
                    tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                End If
            Case 7      'Vínculos
                If Snp("Formula_Pcio_Vinculos") <> "" Then
                    FormOrig = Snp("Formula_Pcio_Vinculos")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                
                Else
                    tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                End If
            Case 8      'Anclajes
            
                If Snp("Formula_Pcio_ANCLAJES") <> "" Then
                    FormOrig = Snp("Formula_Pcio_ANCLAJES")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                Else
                    tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                End If
            
            Case 9      'Bases
                If Snp("Formula_Pcio_BASES") <> "" Then
                    FormOrig = Snp("Formula_Pcio_BASES")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                Else
                    tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                End If
            Case 10     'Barrales
                tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
            Case 11     'Dados
                If Snp("Formula_Pcio_Dados") <> "" Then
                    FormOrig = Snp("Formula_Pcio_Dados")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                Else
                    tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                End If
            Case 12     'Lajas
                If Snp("Formula_Pcio_LAJAS") <> "" Then
                    FormOrig = Snp("Formula_Pcio_lAJAS")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                Else
                    tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                End If
            Case 13     'Mojones
                If Snp("Formula_Pcio_MOJONES") <> "" Then
                    FormOrig = Snp("Formula_Pcio_MOJONES")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                Else
                    tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                End If
            Case 14     'Postes
                If Snp("Formula_Pcio_POSTES") <> "" Then
                    FormOrig = Snp("Formula_Pcio_POSTES")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                Else
                    tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                End If
            Case 15     'Pilares
                If Snp("Formula_Pcio_PILARES") <> "" Then
                    FormOrig = Snp("Formula_Pcio_PILARES")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                Else
                    tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                End If
            Case 16     'Perfiles
                If Snp("Formula_Pcio_PERFIL") <> "" Then
                    FormOrig = Snp("Formula_Pcio_PERFIL")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                Else
                    tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                End If
            Case 17     'Plataformas
                If Snp("Formula_Pcio_Plataf") <> "" Then
                    FormOrig = Snp("Formula_Pcio_Plataf")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                Else
                    tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                End If
            Case 18     'Vigas
                If Snp("Formula_Pcio_VIGAS") <> "" Then
                    FormOrig = Snp("Formula_Pcio_VIGAS")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                Else
                    tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                End If
                
            Case 19     'Vigas puente
                If Snp("Formula_Pcio_VIGASPTE") <> "" Then
                    FormOrig = Snp("Formula_Pcio_VIGASPTE")
                    FormDest = FormOrig
                    FormDest = Reemplazar(FormDest, "CANTIDAD_PRODUCIDA", 1)
                    FormDest = Reemplazar(FormDest, "CANTIDAD", Snp("Cantidad"))
                    FormDest = Reemplazar(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"))

                    If FormDest <> "" Then
                        tbImp("5") = FormDest
                    Else
                        tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                Else
                    tbImp("5") = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                End If
                
            End Select
            tbImp(5) = APunto(tbImp(5), gbSepDec)
            Fd = tbImp("5")
        
            On Error Resume Next
            If Not IsNull(Fd) Then
                Set r = DB.OpenRecordset("Select " & Fd & " as Rdo from Materiales")
                If r.RecordCount > 0 Then
                    r.MoveFirst
                    tbImp("4n") = (Round(r("Rdo"), 3))
                Else
                    tbImp("4n") = 0
                End If
            Else
                tbImp("4n") = 0
            End If
            Set r = Nothing
                
            tbImp("5n") = (Snp("GGrales_xUni_Porc_Base"))
            tbImp("6n") = (Snp("Impuestos_Porc_Base"))
            tbImp("7n") = (Snp("Amort_xUni_Base"))
            tbImp("8n") = (Snp("Amort_xUni_Base"))
            tbImp("9n") = (Snp("Amort_xUni_Base"))
            tbImp("10n") = (Snp("Amort_xUni_Base"))
            tbImp.Update

            Snp.MoveNext
        Loop
    End If

    On Error GoTo 0
    
    'Combino la lista de artículos con sus costos calculados
    mCols = 6
    mFils = -1
    Erase Matriz
    
    xSQL = "SELECT Impresion3.[0] AS Cod, Impresion3.[1] AS Iden, Impresion3.[2] AS Descrip, " _
            & "Sum(Impresion2.[4n]) AS Costo, First(Impresion2.[5n]) AS GGxU, First(Impresion2.[6n]) AS Impu, " _
            & "First(Impresion2.[7n]) AS AxU, [Costo]*[GGxU]/100 AS GGrales, [Costo]*[Impu]/100 AS Impuestos, " _
            & "[Costo]+[GGrales]+[Impuestos]+[AxU] AS CostoT " _
            & "FROM Impresion3 LEFT JOIN Impresion2 ON Impresion3.[0] = Impresion2.[10] " _
            & "GROUP BY Impresion3.[0], Impresion3.[1], Impresion3.[2] " _
            & "ORDER BY Impresion3.[1]"

    Set Costos = IM.OpenRecordset(xSQL)
    If Costos.RecordCount > 0 Then
        Costos.MoveLast: Costos.MoveFirst
        mFils = Costos.RecordCount
        ReDim Matriz(mCols, mFils)
        For i = 0 To mFils - 1
            Matriz(0, i) = i + 1
            Matriz(1, i) = Costos("Cod")
            Matriz(2, i) = Costos("Iden")
            Matriz(3, i) = Costos("Descrip")
            Matriz(4, i) = IIf(IsNull(Costos("CostoT")), 0, Round(Costos("CostoT"), 3))
            Matriz(5, i) = 0
            If i < mFils - 1 Then Costos.MoveNext
        Next i
    End If
    DBGrid1.Enabled = True
    DBGrid1.Refresh
    Screen.MousePointer = 0
End Sub


Private Sub Alta()
    Command3D1.Enabled = True
    Combo1.Enabled = False
    cmdPrint.Enabled = False
    Combo1.Text = "(nuevo)"
    '-----------------------------------------------------
    Text5.SetFocus '<<<
End Sub


Private Sub Form_Load()
    Set Tabla = DB.OpenRecordset("COSTOS")
    Set TabIt = DB.OpenRecordset("COSTOS ITEMS")
    Set Artic = DB.OpenRecordset("ARTICULOS")
        Artic.Index = "Codigo"
    Set Cont = DB.OpenRecordset("CONTADOR LCOSTOS")
    Set Impre = IM.OpenRecordset("IMPRESION")
    Limpio
    Permiso = qPermisos(ByVal gbNivel, "PRO03")
End Sub

Private Sub Limpio()
    Combo1.Clear: Combo1.Tag = "": Combo1.Text = ""
    Combo1.Enabled = True
    Text5 = ""
    BorroFechaL DateText1
    Check1.Value = 0
    Command3D1.Enabled = False
    cmdPrint.Enabled = False
    '---------
    mFils = -1
    mCols = 6
    Erase Matriz
    DBGrid1.Enabled = False
    DBGrid1.Refresh
    ApagoFrame
End Sub

Private Sub OKBut_Click()
    EncontroVal = 0
    ValidoItem
    If EncontroVal = 0 Then
        '----- Subo línea ------
        X = Val(Text3) - 1
        Matriz(4, X) = Format(Text1, "Fixed")
        '------------------------
        ApagoFrame
        DBGrid1.Refresh
        Text3.SetFocus
    End If
End Sub


Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text1) Then
            Text1.Text = ADecimal(gbSepDec, Text1.Text)
            If CDbl(Text1.Text) > 0 Then OKBut.SetFocus
        Else
            Text1 = ""
        End If
    End If
End Sub



Private Sub Text3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Not IsNumeric(Text3) Then
            Text3 = ""
        Else
            If Val(Text3) <= 0 Then
                Text3 = ""
            Else
                X = Val(Text3) - 1
                If X >= mFils Then
                    Text3 = ""
                Else
                    PrendoFrame
                    Text4.Text = Matriz(2, X)
                    Text4.Tag = Matriz(1, X)
                    If CDbl(Matriz(4, X)) > 0 Then Text1.Text = Matriz(4, X)
                    Text1.SetFocus
                End If
            End If
        End If
    End If
End Sub


Private Sub Text5_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text5.Text = UCase(Text5.Text)
        If Text5.Text <> "" Then
            Tabla.Index = "DESCRIPCION"       '<<<
            Tabla.Seek "=", Trim(Text5.Text)  '<<<
            If Not Tabla.NoMatch Then
                If Combo1.Text = "(nuevo)" Then
                    MsgBox "Ya existe !", 48 '<<<
                Else
                    If Trim(Tabla("CODIGO")) = Trim(Combo1.Tag) Then
                        DateText1.SetFocus
                    Else
                        MsgBox "Ya existe !", 48 '<<<
                    End If
                End If
            Else
                DateText1.SetFocus
            End If
        End If
    End If
End Sub


