VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form InfCosPM 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Informe de Costo de Producción Mensual"
   ClientHeight    =   2910
   ClientLeft      =   1095
   ClientTop       =   1485
   ClientWidth     =   6345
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
   HelpContextID   =   9550
   Icon            =   "InfCosPM.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2910
   ScaleWidth      =   6345
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox Combo1 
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
      Left            =   1800
      Sorted          =   -1  'True
      TabIndex        =   2
      Text            =   "Combo1"
      Top             =   1080
      Width           =   3615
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
      Height          =   735
      Left            =   3217
      Picture         =   "InfCosPM.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1800
      Width           =   1095
   End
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
      Height          =   735
      Left            =   2032
      Picture         =   "InfCosPM.frx":09CC
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1800
      Width           =   1095
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   1800
      TabIndex        =   0
      Top             =   600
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
      Left            =   4320
      TabIndex        =   1
      Top             =   600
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
      Top             =   0
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      DiscardSavedData=   -1  'True
      PrintFileLinesPerPage=   60
      WindowShowRefreshBtn=   -1  'True
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Lista base"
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
      TabIndex        =   7
      Top             =   1080
      Width           =   720
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Desde fecha"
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
      TabIndex        =   6
      Top             =   600
      Width           =   915
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Hasta fecha"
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
      Left            =   3240
      TabIndex        =   5
      Top             =   600
      Width           =   870
   End
End
Attribute VB_Name = "InfCosPM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Impre As Recordset
Dim Artic As Recordset
Dim Lista As Recordset
Dim LisIt As Recordset
Dim Qry As QueryDef
Dim Snp As Recordset


Dim Permiso As String

Private Sub Combo1_GotFocus()
    Foco Combo1
End Sub


Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo1, "Costos", "Descripcion", "Codigo", 2, "", Lista
        If Combo1.Tag <> "" Then Command3D1.SetFocus
    End If
End Sub


Private Sub Command3D1_Click()
    If InStr(Permiso, "I") = 0 Then
        MsgBox "No tiene autorización para Imprimir", vbCritical
        Exit Sub
    End If
    
    EncontroVal = 0
    ValidoDatos
    If EncontroVal = 0 Then Imprimir
End Sub

Function ReemplazarYaEstaEnImage(Cadena, Buscar, CambiarX)
    EnTexto = Cadena
    LongCad = Len(EnTexto)
    For lc = 1 To LongCad
        Pos = InStr(1, EnTexto, Buscar)
        If Pos > 0 Then
            EnTexto = Left(EnTexto, Pos - 1) & CambiarX & Right(EnTexto, LongCad - Pos)
        End If
    Next lc
    ReemplazarYaEstaEnImage = EnTexto
End Function

Private Sub Command3D2_Click()
    Unload Me
End Sub


Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText1.Text <> "__/__/____" Then
            If IsDate(DateText1) Then
                DateText2.SetFocus
            Else
               ' BorroFechaL(DateText1)
            End If
        End If
    End If
End Sub


Private Sub DateText2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText2.Text <> "__/__/____" Then
            If Not IsDate(DateText2) Then
                'BorroFechaL(DateText2)
            Else
                If DateValue(DateText2) < DateValue(DateText1) Then
                 '   BorroFechaL(DateText2)
                Else
                    Combo1.SetFocus
                End If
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
    Set Artic = DB.OpenRecordset("Articulos")
    Set Lista = DB.OpenRecordset("Costos")
    Set LisIt = DB.OpenRecordset("Costos Items")
    Lleno Lista, Combo1, "Descripcion"
    
    Limpiar
    Permiso = qPermisos(ByVal gbNivel, "PRO08")
End Sub

Private Sub Imprimir()
    Screen.MousePointer = 11
    
    LisIt.Index = "Lista+Art"
    
    IM.Execute "Delete * from IMPRESION"
    Set Impre = IM.OpenRecordset("IMPRESION")
    
    Set Snp = Nothing
    xCons = "Costo_Produccion_xComputo"
    
    'Set Qry = DB.QueryDefs(xCons)
    'Qry!F1 = DateText1
    'Qry!F2 = DateText2
    'Qry!LC = Combo1.Tag
    'Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    
    xSQL = "Select ARTICULOS_TIPOS.Descripcion, [PRODUCCION DIARIA].ARTICULO, " _
            & "ARTICULOS.IDENTIFICACION, Sum([PRODUCCION DIARIA].[CANT-T1]) AS [T1], " _
            & "Sum([PRODUCCION DIARIA].[CANT-T2]) AS [T2], Sum([PRODUCCION DIARIA].[CANT-T3]) AS [T3], " _
            & "Sum([PRODUCCION DIARIA].[CANT-T4]) AS [T4], [T1]+[T2]+[T3]+[T4] AS CantT " _
            & "From (([PRODUCCION DIARIA] Left Join ARTICULOS On [PRODUCCION DIARIA].ARTICULO = ARTICULOS.CODIGO) " _
            & "Left Join ARTICULOS_TIPOS On ARTICULOS.IdTipo_Articulo = ARTICULOS_TIPOS.IdTipo_Articulo) " _
            & "Where datevalue([PRODUCCION DIARIA].Fecha) >= datevalue('" & DateText1 & "') " _
            & "And datevalue([PRODUCCION DIARIA].Fecha) <= datevalue('" & DateText2 & "') " _
            & "Group By ARTICULOS_TIPOS.Descripcion, [PRODUCCION DIARIA].ARTICULO, ARTICULOS.IDENTIFICACION " _
            & "Order By ARTICULOS_TIPOS.Descripcion, ARTICULOS.IDENTIFICACION"
            
    Set Snp = DB.OpenRecordset(xSQL)
    
    If Snp.RecordCount > 0 Then
        Snp.MoveFirst
        Do Until Snp.EOF
        
            If Snp("CantT") > 0 Then
        
                LisIt.Seek "=", Combo1.Tag, Snp("Articulo")
                If LisIt.NoMatch Then
                    CostoU = 0
                Else
                    CostoU = LisIt("Costo")
                End If
            
                Impre.AddNew
                Impre(0) = DateText1 & " al " & DateText2
                Impre(1) = Snp("Descripcion")
                Impre(2) = Snp("Identificacion")
                Impre(3) = Snp("T1")
                Impre(4) = Snp("T2")
                Impre(5) = Snp("T3")
                Impre(6) = Snp("T4")
                Impre(7) = Snp("CantT")
                Impre(8) = APunto(CostoU, gbSepDec)
                Impre(9) = APunto(CostoU * Snp("CantT"), gbSepDec)
                Impre.Update
            End If
            
            Snp.MoveNext
        Loop
        Screen.MousePointer = 0
      
        Listado "InfCosPM", CrystalReport1
    End If
End Sub
Private Sub Limpiar()
    'BorroFechaL(DateText1)
    'BorroFechaL(DateText2)
    Combo1.Text = "": Combo1.Tag = ""
    
  '  Command3D1.Enabled = False
End Sub

Private Sub ValidoDatos()
End Sub


