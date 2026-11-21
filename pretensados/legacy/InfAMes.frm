VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form InfAMes 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Informe de Asistencia Mensual"
   ClientHeight    =   2580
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
   Icon            =   "InfAMes.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2580
   ScaleWidth      =   6345
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox Combo1 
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
      Left            =   1320
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1080
      Width           =   2895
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
      Left            =   4320
      MaxLength       =   4
      TabIndex        =   1
      Text            =   "Text"
      Top             =   720
      Width           =   975
   End
   Begin VB.ComboBox Combo12 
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
      Left            =   1320
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   720
      Width           =   2895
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
      Height          =   615
      Left            =   3105
      Picture         =   "InfAMes.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1680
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
      Height          =   615
      Left            =   1920
      Picture         =   "InfAMes.frx":09CC
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1680
      Width           =   1095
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
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Destino"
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
      Left            =   600
      TabIndex        =   6
      Top             =   1080
      Width           =   540
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Período"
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
      Left            =   600
      TabIndex        =   5
      Top             =   720
      Width           =   570
   End
End
Attribute VB_Name = "InfAMes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim mi As String
Dim lineas As Integer: Dim hoja As Integer

Dim tMes As TableDef
Dim Tabla As Recordset
Dim Asis As Recordset
Dim Impre As Recordset
Dim Qry As QueryDef
Dim Snp As Recordset

Dim Permiso As String
Private Sub Combo1_GotFocus()
    Foco Combo1
End Sub


Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo1.ListIndex >= 0 Then
            Command3D1.SetFocus
        End If
    End If
End Sub


Private Sub Combo12_GotFocus()
    Foco Combo12
End Sub

Private Sub Combo12_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo12.ListIndex >= 0 Then
            Combo12.Tag = Combo12.ListIndex + 1
            Text1.SetFocus
        End If
    End If
End Sub

Private Sub Command3D1_Click()
    If InStr(Permiso, "I") = 0 Then
        MsgBox "No tiene autorización para Imprimir", vbCritical
        Exit Sub
    End If
    
    EncontroVal = 0
    ValidoDatos
    If EncontroVal = 0 Then Imprimo
End Sub

Private Sub Command3D2_Click()
    Unload Me
End Sub


Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Consultar", vbCritical
        Unload Me
    Else
        Combo12.SetFocus
    End If
End Sub

Private Sub Mando()
If Combo1.ListIndex = 0 Then
    Printer.Font = "Courier New"
    Printer.Orientation = 2
    If Tabla.RecordCount > 0 Then
        lineas = 0: hoja = 0
        prd = Combo12.Text & " " & Text1
        Tabla.MoveLast: Tabla.MoveFirst
        TAnt = ""
        titulo (prd)
        For i = 1 To Tabla.RecordCount
            If lineas > 57 Then
                Printer.NewPage
                titulo (prd)
            End If
            If TAnt <> Tabla("Tur") Then
                Select Case Tabla("Tur")
                    Case "T1"
                    t = "1º Turno"
                    Case "T2"
                    t = "2º Turno"
                    Case "T3"
                    t = "3º Turno"
                    Case "T4"
                    t = "4º Turno"
                    Case "T5"
                    t = "5º Turno"
                End Select
                Printer.Print
                Printer.Print
                Printer.Print "  [ " & t & " ]"
                Printer.Print
                Printer.Print "Empleado                           | 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 | 10| 11| 12| 13| 14| 15| 16| 17| 18| 19| 20| 21| 22| 23| 24| 25| 26| 27| 28| 29| 30| 31"
                Printer.Print mi
                lineas = lineas + 6
                TAnt = Tabla("Tur")
            End If
            Printer.Print Blancos(Tabla("Emp"), 35); "|"; Blancos(Tabla("D1"), 3); "|"; Blancos(Tabla("D2"), 3); "|"; Blancos(Tabla("D3"), 3); "|"; Blancos(Tabla("D4"), 3); "|"; Blancos(Tabla("D5"), 3); "|"; Blancos(Tabla("D6"), 3); "|"; Blancos(Tabla("D7"), 3); "|"; Blancos(Tabla("D8"), 3); "|"; Blancos(Tabla("D9"), 3); "|"; Blancos(Tabla("D10"), 3); "|"; Blancos(Tabla("D11"), 3);
            Printer.Print "|"; Blancos(Tabla("D12"), 3); "|"; Blancos(Tabla("D13"), 3); "|"; Blancos(Tabla("D14"), 3); "|"; Blancos(Tabla("D15"), 3); "|"; Blancos(Tabla("D16"), 3); "|"; Blancos(Tabla("D17"), 3); "|"; Blancos(Tabla("D18"), 3); "|"; Blancos(Tabla("D19"), 3); "|"; Blancos(Tabla("D20"), 3); "|"; Blancos(Tabla("D21"), 3);
            Printer.Print "|"; Blancos(Tabla("D22"), 3); "|"; Blancos(Tabla("D23"), 3); "|"; Blancos(Tabla("D24"), 3); "|"; Blancos(Tabla("D25"), 3); "|"; Blancos(Tabla("D26"), 3); "|"; Blancos(Tabla("D27"), 3); "|"; Blancos(Tabla("D28"), 3); "|"; Blancos(Tabla("D29"), 3); "|"; Blancos(Tabla("D30"), 3); "|"; Blancos(Tabla("D31"), 3)
            lineas = lineas + 1
            If i <> Tabla.RecordCount Then Tabla.MoveNext
        Next i
        Printer.EndDoc
    End If
Else
    Listado "InfAMes", CrystalReport1
End If
End Sub

Sub titulo(prd)
    For M = 1 To 165
        mi = mi & "-"
    Next M
    hoja = hoja + 1
    Printer.Print " Cooperativa Eléctrica"; Tab(143); "Fecha : " & Date
    Printer.Print " de Consumo y Otros Servicios de Saladillo Ltda."; Tab(143); "Hoja  : " & hoja
    Printer.Print " Sección Fábrica de Columnas"
    Printer.Print mi
    Printer.Print
    Printer.FontBold = True
    Printer.Print "  DETALLE MENSUAL DE ASISTENCIA"
    Printer.Print
    Printer.Print "  Período : "; prd
    Printer.FontBold = False
    Printer.Print
    Printer.Print
    lineas = 10
End Sub


Sub CreoTabla()
    On Error GoTo EH
    'Creo un objeto TableDef nuevo
    Set tMes = IM.CreateTableDef("AMes")
    With tMes
        'Creo los campos y los agrego al objeto TableDef nuevo.
        .Fields.Append .CreateField("EMP", dbText)
        .Fields.Append .CreateField("D1", dbText, 5)
        .Fields.Append .CreateField("D2", dbText, 5)
        .Fields.Append .CreateField("D3", dbText, 5)
        .Fields.Append .CreateField("D4", dbText, 5)
        .Fields.Append .CreateField("D5", dbText, 5)
        .Fields.Append .CreateField("D6", dbText, 5)
        .Fields.Append .CreateField("D7", dbText, 5)
        .Fields.Append .CreateField("D8", dbText, 5)
        .Fields.Append .CreateField("D9", dbText, 5)
        .Fields.Append .CreateField("D10", dbText, 5)
        .Fields.Append .CreateField("D11", dbText, 5)
        .Fields.Append .CreateField("D12", dbText, 5)
        .Fields.Append .CreateField("D13", dbText, 5)
        .Fields.Append .CreateField("D14", dbText, 5)
        .Fields.Append .CreateField("D15", dbText, 5)
        .Fields.Append .CreateField("D16", dbText, 5)
        .Fields.Append .CreateField("D17", dbText, 5)
        .Fields.Append .CreateField("D18", dbText, 5)
        .Fields.Append .CreateField("D19", dbText, 5)
        .Fields.Append .CreateField("D20", dbText, 5)
        .Fields.Append .CreateField("D21", dbText, 5)
        .Fields.Append .CreateField("D22", dbText, 5)
        .Fields.Append .CreateField("D23", dbText, 5)
        .Fields.Append .CreateField("D24", dbText, 5)
        .Fields.Append .CreateField("D25", dbText, 5)
        .Fields.Append .CreateField("D26", dbText, 5)
        .Fields.Append .CreateField("D27", dbText, 5)
        .Fields.Append .CreateField("D28", dbText, 5)
        .Fields.Append .CreateField("D29", dbText, 5)
        .Fields.Append .CreateField("D30", dbText, 5)
        .Fields.Append .CreateField("D31", dbText, 5)
        .Fields.Append .CreateField("PER", dbText, 15)
        .Fields.Append .CreateField("TUR", dbText, 2)
        
        'Anexa el objeto TableDef nuevo a la base de datos
        IM.TableDefs.Append tMes
    End With
    On Error GoTo 0
    Exit Sub
EH:
    If Err = 3010 Then Resume Next
End Sub



Private Sub Form_Load()
    Set Asis = DB.OpenRecordset("ASISTENCIAS")
    Set Impre = IM.OpenRecordset("IMPRESION")
    Combo12.AddItem "Enero": Combo12.AddItem "Febrero": Combo12.AddItem "Marzo": Combo12.AddItem "Abril"
    Combo12.AddItem "Mayo": Combo12.AddItem "Junio": Combo12.AddItem "Julio": Combo12.AddItem "Agosto"
    Combo12.AddItem "Septiembre": Combo12.AddItem "Octubre": Combo12.AddItem "Noviembre": Combo12.AddItem "Diciembre"
    Combo1.AddItem "PANTALLA": Combo1.AddItem "IMPRESORA"
    Limpio
    
    Permiso = qPermisos(ByVal gbNivel, "PER03")
End Sub

Private Sub Imprimo()
    Asis.Index = "Fecha+Emp"
    IM.Execute "DELETE * FROM IMPRESION"
    CreoTabla
    Set Tabla = IM.OpenRecordset("AMes")
    IM.Execute "DELETE * FROM AMES"
    
    Set Snp = Nothing
    'Traigo lista de empleados, incluyendo los que fueron
    'dados de baja posteriormente al período considerado
    xCons = "Lista Empleados x Fecha Baja"
    Set Qry = DB.QueryDefs(xCons)
    mb = Format$(Combo12.Tag, "00")
    ab = Format$(Text1, "0000")
    Qry!FB = "01/" & mb & "/" & ab
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        M = Combo12.Tag
        Snp.MoveLast: Snp.MoveFirst
        Do Until Snp.EOF
            'Busco la asistencia del empleado día x día
            Tabla.AddNew
            Tabla("Emp") = Snp("Descripcion")
            Tabla("Tur") = Snp("Turno")
            Tabla("Per") = Combo12.Text & " " & Text1
            For i = 1 To 31
                d = Format$(i, "00")
                M = Format$(Combo12.Tag, "00")
                a = Format$(Text1, "0000")
                F = d & "/" & M & "/" & a
                If IsDate(F) Then
                    Asis.Seek "=", DateValue(F), Snp("Codigo")
                    If Asis.NoMatch Then
                        CA = " "
                    Else
                    '    CA = IIf(IsNull(Asis("Asist")), " ", Asis("Asist"))
                        If IsNull(Asis("Asist")) Then
                            CA = " "
                        Else
                            If Asis("Asist") <> "" Then
                                CA = Asis("Asist")
                            Else
                                CA = " "
                            End If
                        End If
                    End If
                Else
                    CA = " "
                End If
                C = Val(d)
                Tabla(C) = CA
            Next i
            Tabla.Update
            Snp.MoveNext
        Loop
        Mando
        'Elimina el objeto TableDef nuevo
        Tabla.Close
        IM.TableDefs.Delete "AMes"
        Exit Sub
    End If
End Sub

Private Sub Limpio()
    Combo12.ListIndex = Month(Date) - 1
    Combo1.ListIndex = -1
    Text1 = Year(Date)
End Sub

Private Sub ValidoDatos()
    If Combo12.ListIndex < 0 Then
        EncontroVal = 1
        Combo12.SetFocus
        Exit Sub
    Else
        Combo12.Tag = Combo12.ListIndex + 1
    End If
    If Not IsNumeric(Text1) Then
        EncontroVal = 1
        Text1.SetFocus
        Exit Sub
    Else
        If Len(Text1) <> 4 Then
            EncontroVal = 1
            Text1.SetFocus
            Exit Sub
        End If
    End If
    If Combo1.ListIndex < 0 Then
        EncontroVal = 1
        Combo1.SetFocus
        Exit Sub
    End If
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text1) Then
            Text1 = Format(Text1, "0000")
            Combo1.SetFocus
        Else
            Text1 = Year(Date)
        End If
    End If
End Sub


