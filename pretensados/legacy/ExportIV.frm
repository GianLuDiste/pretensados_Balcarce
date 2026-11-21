VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "comctl32.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form ExportIV 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Exportación Libro IVA Ventas"
   ClientHeight    =   7425
   ClientLeft      =   1785
   ClientTop       =   3570
   ClientWidth     =   9180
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
   HelpContextID   =   9500
   Icon            =   "ExportIV.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7425
   ScaleWidth      =   9180
   StartUpPosition =   2  'CenterScreen
   Begin ComctlLib.ListView ListView1 
      Height          =   5895
      Left            =   480
      TabIndex        =   6
      Top             =   1080
      Width           =   8175
      _ExtentX        =   14420
      _ExtentY        =   10398
      View            =   3
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      _Version        =   327682
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      NumItems        =   0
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
      Left            =   7440
      Picture         =   "ExportIV.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   360
      Width           =   975
   End
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Caption         =   "&Exportar"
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
      Left            =   6360
      Picture         =   "ExportIV.frx":0E44
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   360
      Width           =   975
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   1680
      TabIndex        =   4
      Top             =   495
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
      Left            =   4200
      TabIndex        =   5
      Top             =   495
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
      Left            =   5520
      Top             =   600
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
      Left            =   3000
      TabIndex        =   2
      Top             =   495
      Width           =   870
   End
   Begin VB.Label Label1 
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
      Left            =   480
      TabIndex        =   3
      Top             =   495
      Width           =   915
   End
End
Attribute VB_Name = "ExportIV"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Qry As QueryDef
Dim Snp As Recordset
Dim Impre As Recordset
Private Sub Command3D1_Click()
    EncontroVal = 0
    ValidarDatos
    If EncontroVal = 0 Then
    
       'Se le envía el control ListView y el path y nombre del Txt
       Exportar ListView1, App.Path & "\IVA_Ventas.txt"
    End If
End Sub

Private Sub Command3D2_Click()
    Limpiar
    DateText1.SetFocus
End Sub

Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText1.Text <> "__/__/____" Then
            If IsDate(DateText1) Then
                DateText2.SetFocus
            Else
                BorroFechaL DateText1
            End If
        End If
    End If
End Sub

Private Sub DateText2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText2.Text <> "__/__/____" Then
            If Not IsDate(DateText2) Then
                BorroFechaL DateText2
            Else
                If DateValue(DateText2) < DateValue(DateText1) Then
                    BorroFechaL DateText2
                Else
                    FillList
                End If
            End If
        End If
    End If
End Sub

Private Sub Form_Activate()
    DateText1.SetFocus
End Sub

Private Sub Form_Load()
    Set Impre = IM.OpenRecordset("IMPRESION")
    Limpiar
End Sub

Public Sub Exportar(ListView As ListView, PathArchivo As String)
    'Diseño IVA Ventas
    'IdEmpresa      (3 para todos los casos)
    'Tipo_Cpte      (FA,NC,ND,RC)
    'Anio
    'Mes
    'Fecha_fac
    'Letra
    'Sucursal
    'Numero
    'Estado         A = Activa, X = Anulada
    'TipoIva        Tipos Iva
    'NombreCliente                              1 RI
    'Cuit           Sin Signos                  2 RNI
    'NetoGrabado    21                          3 EX
    'Iva21                                      4 NR
    'NetoGrabado    27                          6 RMT
    'Iva21                                      7 UNC
    'NetoGrabado    10,5                       10 CF
    'Iva21
    'NoGravados
    'PercepcionIB
    'Total
        
    'Función que exporta el contenido del ListView  al archivo de texto
    Dim Linea As String, X As Integer, i As Integer

    'Abrir un archivo para guardar los datos del ListView
    Open PathArchivo For Output As #1

    
    'LOS TITULOS NO SE GUARDAN
    'Recorrer los encabezados para guardar el caption
'    For i = 1 To ListView1.ColumnHeaders.Count
'        Linea = Linea & ListView1.ColumnHeaders(i).Text & vbTab
'    Next

    'Imprimir la línea
'    Print #1, Linea

    'Recorrer cada Item y Subitem
    For i = 1 To ListView.ListItems.Count
        'texto del Item
        Linea = ListView.ListItems(i) & vbTab
        'texto de los SubItems
        For X = 1 To ListView1.ColumnHeaders.Count - 1
            Linea = Linea & ListView.ListItems.Item(i).SubItems(X) & vbTab
        Next
        'Imprimir la linea
        Print #1, Linea
    Next
    
    'Cerrar
    Close
    MsgBox "Se ha exportado el archivo satisfactoriamente", vbInformation
End Sub
Private Sub FillList()
    'Variable de objeto para los items
    Dim UnItem As ListItem
    With ListView1
        .ColumnHeaders.Clear
        
        'Agrego las columnas al ListView
        .ColumnHeaders.Add , , "N° Int.", 600, lvwColumnLeft
        .ColumnHeaders.Add , , "Emp.", 300, lvwColumnCenter
        .ColumnHeaders.Add , , "Tipo", 400, lvwColumnCenter
        .ColumnHeaders.Add , , "Año", 400, lvwColumnCenter
        .ColumnHeaders.Add , , "Mes", 400, lvwColumnCenter
        .ColumnHeaders.Add , , "Fecha", 800, lvwColumnCenter
        .ColumnHeaders.Add , , "Letra", 300, lvwColumnCenter
        .ColumnHeaders.Add , , "Suc.", 500, lvwColumnCenter
        .ColumnHeaders.Add , , "Número", 900, lvwColumnCenter
        .ColumnHeaders.Add , , "Est.", 300, lvwColumnCenter
        .ColumnHeaders.Add , , "IVA", 300, lvwColumnCenter
        .ColumnHeaders.Add , , "Cliente", 2300, lvwColumnLeft
        .ColumnHeaders.Add , , "CUIT", 1200, lvwColumnCenter
        .ColumnHeaders.Add , , "Neto Grav. 21", 1100, lvwColumnRight
        .ColumnHeaders.Add , , "IVA 21%", 900, lvwColumnRight
        .ColumnHeaders.Add , , "Neto Grav. 27", 1100, lvwColumnRight
        .ColumnHeaders.Add , , "IVA 27%", 900, lvwColumnRight
        .ColumnHeaders.Add , , "Neto Grav. 10.5", 1100, lvwColumnRight
        .ColumnHeaders.Add , , "IVA 10.5", 900, lvwColumnRight
        .ColumnHeaders.Add , , "No Grav.", 1100, lvwColumnRight
        .ColumnHeaders.Add , , "Perc. IIBB", 1100, lvwColumnRight
        .ColumnHeaders.Add , , "Total", 1200, lvwColumnRight

        'Vista detalle
        .View = lvwReport

    End With
    
    'IdEmpresa (3), Tipo_Cbte, Año, Mes, Fecha_fac, Letra, Sucursal, Numero, Estado, TipoIva, NombreCliente
    'Cuit, NetoGravado, Iva21, NetoGravado, Iva27, NetoGravado, Iva10.5, NoGravado, PercepcionIIBB, Total

    xSQL = "SELECT [Nro-Int], 3 as Emp, Facturas.Doc, Year([Facturas]![Fecha]) AS AAAA, Month([Facturas]![Fecha]) AS MM, Facturas.Fecha, " _
        & " Facturas.Letra, Facturas.Sucursal, [Nro-Fac], Facturas.Estado, Clientes.IVA, Clientes.[Razon-Social], Clientes.CUIT, " _
        & " Facturas.[Importe-Total], Facturas.[Porc-IVA], Facturas.[Importe-IVA], Facturas.[Importe-Neto], Facturas.[Importe-IIBB] " _
        & " FROM Facturas LEFT JOIN Clientes ON Facturas.Cliente = Clientes.Codigo " _
        & " WHERE DATEVALUE(Facturas.Fecha) >= DATEVALUE(' " & DateText1.Text & "') AND DATEVALUE(Facturas.Fecha) <= DATEVALUE(' " & DateText2.Text & "')" _
        & " ORDER BY FACTURAS.LETRA, FACTURAS.SUCURSAL, FACTURAS.[NRO-FAC]"

    Set Snp = DB.OpenRecordset(xSQL)
    If Snp.RecordCount <> 0 Then
        Snp.MoveFirst
        Do Until Snp.EOF
        
            Est = IIf(Snp("Estado") = "A", "X", "A")    'A = Activa, X = Anulada
            Select Case Snp("Iva")      '1 RI, 2 RNI, 3 EX, 4 NR, 6 RMT, 7 UNC, 10 CF
                Case 1  'RI
                    xIva = 1
                Case 2  'RNI
                    xIva = 2
                Case 3  'RMT
                    xIva = 6
                Case 4  '?
                    xIva = 7
                Case 5  'CF
                    xIva = 10
                Case 6  'EX
                    xIva = 3
            End Select
            
            Elemento = Snp("Nro-Int")
     '       If Snp("Porc-IVA") = 0 Then
                
     '       Else
              '  Elemento = Snp("Importe-Total")
     '       End If
     
            'Corrijo el IVA de las "B"
            If Snp("Letra") = "A" Or Snp("Letra") = "X" Then
                ImpTOT = Format(Snp("Importe-Total"), "Fixed")
                ImpIVA = Format(Snp("Importe-IVA"), "Fixed")
                ImpNET = Format(Snp("Importe-Neto"), "Fixed")
            End If
            If Snp("Letra") = "B" Then
                ImpNET = Format(Snp("Importe-Neto"), "Fixed")
                
                ImpTOT = Format(Snp("Importe-Total") / 1.21, "Fixed")
                ImpIVA = Format(Snp("Importe-Neto") - ImpTOT, "Fixed")
            End If
     
            'Resto las NC
            If Snp("Doc") = "NC" Then
                ImpTOT = ImpTOT * (-1)
                ImpIVA = ImpIVA * (-1)
                ImpNET = ImpNET * (-1)
            End If
            
            If Snp("Estado") = "A" Then
                Set UnItem = ListView1.ListItems.Add(, , Elemento)
                UnItem.SubItems(1) = Snp("Emp")
                UnItem.SubItems(2) = Snp("Doc")
                UnItem.SubItems(3) = Snp("AAAA")
                UnItem.SubItems(4) = Format(Snp("MM"), "00")
                UnItem.SubItems(5) = Snp("Fecha")
                UnItem.SubItems(6) = Snp("Letra")
                UnItem.SubItems(7) = Format(Snp("Sucursal"), "0000")
                UnItem.SubItems(8) = Format(Snp("Nro-Fac"), "00000000")
                UnItem.SubItems(9) = Est
                UnItem.SubItems(10) = 0
                UnItem.SubItems(11) = "ANULADA"
                UnItem.SubItems(12) = " "
                UnItem.SubItems(13) = Format(0, "Fixed")
                UnItem.SubItems(14) = Format(0, "Fixed")
                UnItem.SubItems(15) = Format(0, "Fixed")
                UnItem.SubItems(16) = Format(0, "Fixed")
                UnItem.SubItems(17) = Format(0, "Fixed")
                UnItem.SubItems(18) = Format(0, "Fixed")
                UnItem.SubItems(19) = Format(0, "Fixed")
                UnItem.SubItems(20) = Format(0, "Fixed")
                UnItem.SubItems(21) = Format(0, "Fixed")
            Else
                Set UnItem = ListView1.ListItems.Add(, , Elemento)
                UnItem.SubItems(1) = Snp("Emp")
                UnItem.SubItems(2) = Snp("Doc")
                UnItem.SubItems(3) = Snp("AAAA")
                UnItem.SubItems(4) = Format(Snp("MM"), "00")
                UnItem.SubItems(5) = Snp("Fecha")
                UnItem.SubItems(6) = Snp("Letra")
                UnItem.SubItems(7) = Format(Snp("Sucursal"), "0000")
                UnItem.SubItems(8) = Format(Snp("Nro-Fac"), "00000000")
                UnItem.SubItems(9) = Est
                UnItem.SubItems(10) = xIva
                If Snp("Razon-Social") <> "" Then UnItem.SubItems(11) = Snp("Razon-Social")
                If Snp("CUIT") <> "" Then UnItem.SubItems(12) = Snp("CUIT")
                'UnItem.SubItems(13) = Format(Snp("Importe-Total"), "Fixed")
                'UnItem.SubItems(14) = Format(Snp("Importe-IVA"), "Fixed")
                UnItem.SubItems(13) = ImpTOT
                UnItem.SubItems(14) = ImpIVA
                UnItem.SubItems(15) = Format(0, "Fixed")
                UnItem.SubItems(16) = Format(0, "Fixed")
                UnItem.SubItems(17) = Format(0, "Fixed")
                UnItem.SubItems(18) = Format(0, "Fixed")
                UnItem.SubItems(19) = Format(0, "Fixed")
                UnItem.SubItems(20) = Format(0, "Fixed")
                UnItem.SubItems(21) = ImpNET
            End If
            Snp.MoveNext
        Loop
    End If

    'Eliminamos el objeto LisItem
    Set UnItem = Nothing
End Sub



 



Private Sub Limpiar()
    BorroFechaL DateText1
    BorroFechaL DateText2

    ListView1.ListItems.Clear
End Sub

Private Sub ValidarDatos()
    If Not IsDate(DateText1) Then
        EncontroVal = 1
        BorroFechaL DateText1
        DateText1.SetFocus
        Exit Sub
    End If
    If Not IsDate(DateText2) Then
        EncontroVal = 1
        BorroFechaL DateText2
        DateText2.SetFocus
        Exit Sub
    Else
        If DateValue(DateText2) < DateValue(DateText1) Then
            BorroFechaL DateText2
            EncontroVal = 1
            DateText2.SetFocus
            Exit Sub
        End If
    End If
End Sub

