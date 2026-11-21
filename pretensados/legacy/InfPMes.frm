VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form InfPMes 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Informe de Producción Mensual"
   ClientHeight    =   2340
   ClientLeft      =   1095
   ClientTop       =   1485
   ClientWidth     =   5955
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
   Icon            =   "InfPMes.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2340
   ScaleWidth      =   5955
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
      Top             =   840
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
      Top             =   480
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
      Top             =   480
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
      Picture         =   "InfPMes.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1440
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
      Picture         =   "InfPMes.frx":09CC
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1440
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
      Top             =   840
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
      Top             =   480
      Width           =   570
   End
End
Attribute VB_Name = "InfPMes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim mi As String
Dim lineas As Integer: Dim hoja As Integer

Dim tMes As TableDef
Dim Tabla As Recordset
Dim ProD As Recordset
Dim Impre As Recordset
Dim Qry As QueryDef
Dim Snp As Recordset

Dim Permiso As String
Private Sub Mando()
If Combo1.ListIndex = 0 Then
    Tur1 = 0: Tur2 = 0: Tur3 = 0: Tur4 = 0
    Printer.Font = "Courier New"
    Printer.Orientation = 2
    If Tabla.RecordCount > 0 Then
        lineas = 0: hoja = 0
        prd = Combo12.Text & " " & Text1
        Tabla.MoveLast: Tabla.MoveFirst
        ArtAnt = ""
        titulo (prd)
        For i = 1 To Tabla.RecordCount
            If lineas > 57 Then
                Printer.NewPage
                titulo (prd)
            End If
            If ArtAnt <> Tabla("Art") Then
                If Tabla("ST1") > 0 Or Tabla("ST2") > 0 Or Tabla("ST3") > 0 Or Tabla("ST4") > 0 Then
                    Printer.Print
                    Printer.Print "  [ " & Tabla("Art") & " ]"; Tab(40); "Total 1º T : " & Tabla("ST1"); "  /  Total 2º T : " & Tabla("ST2"); "  /  Total 3º T : " & Tabla("ST3"); "  /  Total 4º T : " & Tabla("ST4")
                    Printer.Print mi
                    lineas = lineas + 3
                    Tur1 = Tur1 + Tabla("ST1")
                    Tur2 = Tur2 + Tabla("ST2")
                    Tur3 = Tur3 + Tabla("ST3")
                    Tur4 = Tur4 + Tabla("ST4")
                    ArtAnt = Tabla("Art")
                End If
            End If
            If Tabla("ST1") > 0 Or Tabla("ST2") > 0 Or Tabla("ST3") > 0 Or Tabla("ST4") > 0 Then Detalle

            If i <> Tabla.RecordCount Then Tabla.MoveNext
        Next i
        '---------------
        'Totales x Turno
        Printer.Print
        Printer.Print
        Printer.Print "               Producción Total   -->   1º Turno: " & Tur1 & "   /   2º Turno: " & Tur2 & "   /   3º Turno: " & Tur3 & "   /   4º Turno: " & Tur4
        Printer.Print
        Printer.Print "               Producción Total Turnos 1, 2, 3 y 4  -->  " & Val(Tur1) + Val(Tur2) + Val(Tur3) + Val(Tur4)
        '---------------
        Printer.EndDoc
    End If
Else
    Listado "InfPMes", CrystalReport1
End If
End Sub

Private Sub Detalle()
    Printer.Print "       |  1 |  2 |  3 |  4 |  5 |  6 |  7 |  8 |  9 | 10 | 11 | 12 | 13 | 14 | 15 | 16 | 17 | 18 | 19 | 20 | 21 | 22 | 23 | 24 | 25 | 26 | 27 | 28 | 29 | 30 | 31"
    Printer.Print "  1º T |"; Tabla("D1-1") & " |" & Tabla("D2-1") & " |" & Tabla("D3-1") & " |" & Tabla("D4-1") & " |" & Tabla("D5-1") & " |" & Tabla("D6-1") & " |" & Tabla("D7-1") & " |" & Tabla("D8-1") & " |" & Tabla("D9-1") & " |" & Tabla("D10-1") & " |" & Tabla("D11-1") & " |" & Tabla("D12-1") & " |" & Tabla("D13-1") & " |" & Tabla("D14-1") & " |" & Tabla("D15-1") & " |" & Tabla("D16-1") & " |";
    Printer.Print Tabla("D17-1") & " |" & Tabla("D18-1") & " |" & Tabla("D19-1") & " |" & Tabla("D20-1") & " |" & Tabla("D21-1") & " |" & Tabla("D22-1") & " |" & Tabla("D23-1") & " |" & Tabla("D24-1") & " |" & Tabla("D25-1") & " |" & Tabla("D26-1") & " |" & Tabla("D27-1") & " |" & Tabla("D28-1") & " |" & Tabla("D29-1") & " |" & Tabla("D30-1") & " |" & Tabla("D31-1")
    Printer.Print "  2º T |"; Tabla("D1-2") & " |" & Tabla("D2-2") & " |" & Tabla("D3-2") & " |" & Tabla("D4-2") & " |" & Tabla("D5-2") & " |" & Tabla("D6-2") & " |" & Tabla("D7-2") & " |" & Tabla("D8-2") & " |" & Tabla("D9-2") & " |" & Tabla("D10-2") & " |" & Tabla("D11-2") & " |" & Tabla("D12-2") & " |" & Tabla("D13-2") & " |" & Tabla("D14-2") & " |" & Tabla("D15-2") & " |" & Tabla("D16-2") & " |";
    Printer.Print Tabla("D17-2") & " |" & Tabla("D18-2") & " |" & Tabla("D19-2") & " |" & Tabla("D20-2") & " |" & Tabla("D21-2") & " |" & Tabla("D22-2") & " |" & Tabla("D23-2") & " |" & Tabla("D24-2") & " |" & Tabla("D25-2") & " |" & Tabla("D26-2") & " |" & Tabla("D27-2") & " |" & Tabla("D28-2") & " |" & Tabla("D29-2") & " |" & Tabla("D30-2") & " |" & Tabla("D31-2")
    Printer.Print "  3º T |"; Tabla("D1-3") & " |" & Tabla("D2-3") & " |" & Tabla("D3-3") & " |" & Tabla("D4-3") & " |" & Tabla("D5-3") & " |" & Tabla("D6-3") & " |" & Tabla("D7-3") & " |" & Tabla("D8-3") & " |" & Tabla("D9-3") & " |" & Tabla("D10-3") & " |" & Tabla("D11-3") & " |" & Tabla("D12-3") & " |" & Tabla("D13-3") & " |" & Tabla("D14-3") & " |" & Tabla("D15-3") & " |" & Tabla("D16-3") & " |";
    Printer.Print Tabla("D17-3") & " |" & Tabla("D18-3") & " |" & Tabla("D19-3") & " |" & Tabla("D20-3") & " |" & Tabla("D21-3") & " |" & Tabla("D22-3") & " |" & Tabla("D23-3") & " |" & Tabla("D24-3") & " |" & Tabla("D25-3") & " |" & Tabla("D26-3") & " |" & Tabla("D27-3") & " |" & Tabla("D28-3") & " |" & Tabla("D29-3") & " |" & Tabla("D30-3") & " |" & Tabla("D31-3")
    Printer.Print "  4º T |"; Tabla("D1-4") & " |" & Tabla("D2-4") & " |" & Tabla("D3-4") & " |" & Tabla("D4-4") & " |" & Tabla("D5-4") & " |" & Tabla("D6-4") & " |" & Tabla("D7-4") & " |" & Tabla("D8-4") & " |" & Tabla("D9-4") & " |" & Tabla("D10-4") & " |" & Tabla("D11-4") & " |" & Tabla("D12-4") & " |" & Tabla("D13-4") & " |" & Tabla("D14-4") & " |" & Tabla("D15-4") & " |" & Tabla("D16-4") & " |";
    Printer.Print Tabla("D17-4") & " |" & Tabla("D18-4") & " |" & Tabla("D19-4") & " |" & Tabla("D20-4") & " |" & Tabla("D21-4") & " |" & Tabla("D22-4") & " |" & Tabla("D23-4") & " |" & Tabla("D24-4") & " |" & Tabla("D25-4") & " |" & Tabla("D26-4") & " |" & Tabla("D27-4") & " |" & Tabla("D28-4") & " |" & Tabla("D29-4") & " |" & Tabla("D30-4") & " |" & Tabla("D31-4")
    Printer.Print
    lineas = lineas + 6
End Sub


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
    Printer.Print "  DETALLE MENSUAL DE PRODUCCION"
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
    Set tMes = IM.CreateTableDef("PMes")
    With tMes
        'Creo los campos y los agrego al objeto TableDef nuevo.
        .Fields.Append .CreateField("ART", dbText)
        '1º Turno
        .Fields.Append .CreateField("D1-1", dbText, 4)
        .Fields.Append .CreateField("D2-1", dbText, 4)
        .Fields.Append .CreateField("D3-1", dbText, 4)
        .Fields.Append .CreateField("D4-1", dbText, 4)
        .Fields.Append .CreateField("D5-1", dbText, 4)
        .Fields.Append .CreateField("D6-1", dbText, 4)
        .Fields.Append .CreateField("D7-1", dbText, 4)
        .Fields.Append .CreateField("D8-1", dbText, 4)
        .Fields.Append .CreateField("D9-1", dbText, 4)
        .Fields.Append .CreateField("D10-1", dbText, 4)
        .Fields.Append .CreateField("D11-1", dbText, 4)
        .Fields.Append .CreateField("D12-1", dbText, 4)
        .Fields.Append .CreateField("D13-1", dbText, 4)
        .Fields.Append .CreateField("D14-1", dbText, 4)
        .Fields.Append .CreateField("D15-1", dbText, 4)
        .Fields.Append .CreateField("D16-1", dbText, 4)
        .Fields.Append .CreateField("D17-1", dbText, 4)
        .Fields.Append .CreateField("D18-1", dbText, 4)
        .Fields.Append .CreateField("D19-1", dbText, 4)
        .Fields.Append .CreateField("D20-1", dbText, 4)
        .Fields.Append .CreateField("D21-1", dbText, 4)
        .Fields.Append .CreateField("D22-1", dbText, 4)
        .Fields.Append .CreateField("D23-1", dbText, 4)
        .Fields.Append .CreateField("D24-1", dbText, 4)
        .Fields.Append .CreateField("D25-1", dbText, 4)
        .Fields.Append .CreateField("D26-1", dbText, 4)
        .Fields.Append .CreateField("D27-1", dbText, 4)
        .Fields.Append .CreateField("D28-1", dbText, 4)
        .Fields.Append .CreateField("D29-1", dbText, 4)
        .Fields.Append .CreateField("D30-1", dbText, 4)
        .Fields.Append .CreateField("D31-1", dbText, 4)
        '2º Turno
        .Fields.Append .CreateField("D1-2", dbText, 4)
        .Fields.Append .CreateField("D2-2", dbText, 4)
        .Fields.Append .CreateField("D3-2", dbText, 4)
        .Fields.Append .CreateField("D4-2", dbText, 4)
        .Fields.Append .CreateField("D5-2", dbText, 4)
        .Fields.Append .CreateField("D6-2", dbText, 4)
        .Fields.Append .CreateField("D7-2", dbText, 4)
        .Fields.Append .CreateField("D8-2", dbText, 4)
        .Fields.Append .CreateField("D9-2", dbText, 4)
        .Fields.Append .CreateField("D10-2", dbText, 4)
        .Fields.Append .CreateField("D11-2", dbText, 4)
        .Fields.Append .CreateField("D12-2", dbText, 4)
        .Fields.Append .CreateField("D13-2", dbText, 4)
        .Fields.Append .CreateField("D14-2", dbText, 4)
        .Fields.Append .CreateField("D15-2", dbText, 4)
        .Fields.Append .CreateField("D16-2", dbText, 4)
        .Fields.Append .CreateField("D17-2", dbText, 4)
        .Fields.Append .CreateField("D18-2", dbText, 4)
        .Fields.Append .CreateField("D19-2", dbText, 4)
        .Fields.Append .CreateField("D20-2", dbText, 4)
        .Fields.Append .CreateField("D21-2", dbText, 4)
        .Fields.Append .CreateField("D22-2", dbText, 4)
        .Fields.Append .CreateField("D23-2", dbText, 4)
        .Fields.Append .CreateField("D24-2", dbText, 4)
        .Fields.Append .CreateField("D25-2", dbText, 4)
        .Fields.Append .CreateField("D26-2", dbText, 4)
        .Fields.Append .CreateField("D27-2", dbText, 4)
        .Fields.Append .CreateField("D28-2", dbText, 4)
        .Fields.Append .CreateField("D29-2", dbText, 4)
        .Fields.Append .CreateField("D30-2", dbText, 4)
        .Fields.Append .CreateField("D31-2", dbText, 4)
        '3º Turno
        .Fields.Append .CreateField("D1-3", dbText, 4)
        .Fields.Append .CreateField("D2-3", dbText, 4)
        .Fields.Append .CreateField("D3-3", dbText, 4)
        .Fields.Append .CreateField("D4-3", dbText, 4)
        .Fields.Append .CreateField("D5-3", dbText, 4)
        .Fields.Append .CreateField("D6-3", dbText, 4)
        .Fields.Append .CreateField("D7-3", dbText, 4)
        .Fields.Append .CreateField("D8-3", dbText, 4)
        .Fields.Append .CreateField("D9-3", dbText, 4)
        .Fields.Append .CreateField("D10-3", dbText, 4)
        .Fields.Append .CreateField("D11-3", dbText, 4)
        .Fields.Append .CreateField("D12-3", dbText, 4)
        .Fields.Append .CreateField("D13-3", dbText, 4)
        .Fields.Append .CreateField("D14-3", dbText, 4)
        .Fields.Append .CreateField("D15-3", dbText, 4)
        .Fields.Append .CreateField("D16-3", dbText, 4)
        .Fields.Append .CreateField("D17-3", dbText, 4)
        .Fields.Append .CreateField("D18-3", dbText, 4)
        .Fields.Append .CreateField("D19-3", dbText, 4)
        .Fields.Append .CreateField("D20-3", dbText, 4)
        .Fields.Append .CreateField("D21-3", dbText, 4)
        .Fields.Append .CreateField("D22-3", dbText, 4)
        .Fields.Append .CreateField("D23-3", dbText, 4)
        .Fields.Append .CreateField("D24-3", dbText, 4)
        .Fields.Append .CreateField("D25-3", dbText, 4)
        .Fields.Append .CreateField("D26-3", dbText, 4)
        .Fields.Append .CreateField("D27-3", dbText, 4)
        .Fields.Append .CreateField("D28-3", dbText, 4)
        .Fields.Append .CreateField("D29-3", dbText, 4)
        .Fields.Append .CreateField("D30-3", dbText, 4)
        .Fields.Append .CreateField("D31-3", dbText, 4)
        '4º Turno
        .Fields.Append .CreateField("D1-4", dbText, 4)
        .Fields.Append .CreateField("D2-4", dbText, 4)
        .Fields.Append .CreateField("D3-4", dbText, 4)
        .Fields.Append .CreateField("D4-4", dbText, 4)
        .Fields.Append .CreateField("D5-4", dbText, 4)
        .Fields.Append .CreateField("D6-4", dbText, 4)
        .Fields.Append .CreateField("D7-4", dbText, 4)
        .Fields.Append .CreateField("D8-4", dbText, 4)
        .Fields.Append .CreateField("D9-4", dbText, 4)
        .Fields.Append .CreateField("D10-4", dbText, 4)
        .Fields.Append .CreateField("D11-4", dbText, 4)
        .Fields.Append .CreateField("D12-4", dbText, 4)
        .Fields.Append .CreateField("D13-4", dbText, 4)
        .Fields.Append .CreateField("D14-4", dbText, 4)
        .Fields.Append .CreateField("D15-4", dbText, 4)
        .Fields.Append .CreateField("D16-4", dbText, 4)
        .Fields.Append .CreateField("D17-4", dbText, 4)
        .Fields.Append .CreateField("D18-4", dbText, 4)
        .Fields.Append .CreateField("D19-4", dbText, 4)
        .Fields.Append .CreateField("D20-4", dbText, 4)
        .Fields.Append .CreateField("D21-4", dbText, 4)
        .Fields.Append .CreateField("D22-4", dbText, 4)
        .Fields.Append .CreateField("D23-4", dbText, 4)
        .Fields.Append .CreateField("D24-4", dbText, 4)
        .Fields.Append .CreateField("D25-4", dbText, 4)
        .Fields.Append .CreateField("D26-4", dbText, 4)
        .Fields.Append .CreateField("D27-4", dbText, 4)
        .Fields.Append .CreateField("D28-4", dbText, 4)
        .Fields.Append .CreateField("D29-4", dbText, 4)
        .Fields.Append .CreateField("D30-4", dbText, 4)
        .Fields.Append .CreateField("D31-4", dbText, 4)
        'Subtotales
        .Fields.Append .CreateField("ST1", dbInteger)
        .Fields.Append .CreateField("ST2", dbInteger)
        .Fields.Append .CreateField("ST3", dbInteger)
        .Fields.Append .CreateField("ST4", dbInteger)
        .Fields.Append .CreateField("PER", dbText, 15)
        'Totales
'        .Fields.Append .CreateField("T1", dbInteger)
'        .Fields.Append .CreateField("T2", dbInteger)
'        .Fields.Append .CreateField("T3", dbInteger)
'        .Fields.Append .CreateField("T4", dbInteger)
        
        ' Anexa el objeto TableDef nuevo a la base de datos
        IM.TableDefs.Append tMes
    End With
    On Error GoTo 0
    Exit Sub
EH:
    If Err = 3010 Then Resume Next
End Sub



Private Sub Form_Load()
    Set ProD = DB.OpenRecordset("PRODUCCION DIARIA")
    Set Impre = IM.OpenRecordset("IMPRESION")
    Combo12.AddItem "Enero": Combo12.AddItem "Febrero": Combo12.AddItem "Marzo": Combo12.AddItem "Abril"
    Combo12.AddItem "Mayo": Combo12.AddItem "Junio": Combo12.AddItem "Julio": Combo12.AddItem "Agosto"
    Combo12.AddItem "Septiembre": Combo12.AddItem "Octubre": Combo12.AddItem "Noviembre": Combo12.AddItem "Diciembre"
    Combo1.AddItem "PANTALLA": Combo1.AddItem "IMPRESORA"
    Limpio
    Permiso = qPermisos(ByVal gbNivel, "PRO07")
End Sub

Private Sub Imprimo()
    Screen.MousePointer = 11
    ProD.Index = "Fecha+Art"
    IM.Execute "DELETE * FROM IMPRESION"
    CreoTabla
    Set Tabla = IM.OpenRecordset("PMes")
    IM.Execute "DELETE * FROM PMES"
    
    Set Snp = Nothing
    'Traigo lista de artículos
    xCons = "Lista articulos"
    Set Qry = DB.QueryDefs(xCons)
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        M = Combo12.Tag
        Snp.MoveLast: Snp.MoveFirst
        Tur1 = 0
        Tur2 = 0
        Tur3 = 0
        Tur4 = 0
        Do Until Snp.EOF
            'Busco la producción del artículo día x día
            Ac1 = 0
            Ac2 = 0
            Ac3 = 0
            Ac4 = 0
            Tabla.AddNew
            Tabla("Art") = Snp("Identificacion")
            Tabla("Per") = Combo12.Text & " " & Text1
            For i = 1 To 31
                d = Format$(i, "00")
                M = Format$(Combo12.Tag, "00")
                a = Format$(Text1, "0000")
                F = d & "/" & M & "/" & a
                If IsDate(F) Then
                    ProD.Seek "=", DateValue(F), Snp("Codigo")
                    If ProD.NoMatch Then
                        UNO = 0
                        DOS = 0
                        TRES = 0
                        CUATRO = 0
                    Else
                        UNO = ProD("Cant-T1")
                        DOS = ProD("Cant-T2")
                        TRES = ProD("Cant-T3")
                        CUATRO = ProD("Cant-T4")
                        Ac1 = Ac1 + UNO
                        Ac2 = Ac2 + DOS
                        Ac3 = Ac3 + TRES
                        Ac4 = Ac4 + CUATRO
                    End If
                Else
                    UNO = 0
                    DOS = 0
                    TRES = 0
                    CUATRO = 0
                End If
                C = Val(d)
                If UNO = 0 Then
                    Tabla(C) = Space(3)
                Else
                    Tabla(C) = BlancosIzq(Trim(UNO), 3)
                End If
                If DOS = 0 Then
                    Tabla(C + 31) = Space(3)
                Else
                    Tabla(C + 31) = BlancosIzq(Trim(DOS), 3)
                End If
                If TRES = 0 Then
                    Tabla(C + 62) = Space(3)
                Else
                    Tabla(C + 62) = BlancosIzq(Trim(TRES), 3)
                End If
                If CUATRO = 0 Then
                    Tabla(C + 93) = Space(3)
                Else
                    Tabla(C + 93) = BlancosIzq(Trim(CUATRO), 3)
                End If
            Next i
            Tabla("ST1") = Ac1
            Tabla("ST2") = Ac2
            Tabla("ST3") = Ac3
            Tabla("ST4") = Ac4
            Tabla.Update
            Snp.MoveNext
        Loop
        Mando
                
        'Elimina el objeto TableDef nuevo
        Tabla.Close
        IM.TableDefs.Delete "PMes"

        Screen.MousePointer = 0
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


