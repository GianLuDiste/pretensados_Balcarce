Attribute VB_Name = "Rutinas"
'**************************************************************
'*                                                            *
'*          María Eugenia Sidahmed   (1998-2009)              *
'*      Emparanza 2995 - Saladillo (7260) Bs.As.              *
'*    TE:(02344)43-1439    E-mail: msidahmed@coopsal.com.ar   *
'*                                                            *
'**************************************************************
'
'
' VARIABLES GLOBALES
'
Global gbUser As String
Global gbNivel As Long

Global DataPath As String
Global RptPath As String

Global DB As Database
Global IM As Database
Global SG As Database
Global BG As Database

Global Matriz()                     'Array de uso generalizado
Global mFils As Long
Global mCols As Long
Global Matriz1()
Global mFils1 As Long
Global mCols1 As Long
Global Matriz2()
Global mFils2 As Long
Global mCols2 As Long
Global gOC As Long                  'Para búsqueda de Ordenes de Compra
Global gDeuda As Long               'Para imprimir FA
Global gListaC As Integer           'Código de Lista de Costos activa


Global mAsien()                     'Array para edición de preasientos
Global mAsienFils As Integer        'de imputación contable
Global mAsienCols As Integer

Global EncontroVal As Integer

'Global gbAbon As Long
'Global gbCta As Long
'Global gbCbte As Long
'Global gbArrastre As Boolean        'Se usa como flag para saber si el módulo fue llamado por otro
Global gbSepDec As String * 1
Global gbSepMil As String * 1
'Global gbZona As String * 1         'Zona I y Zona II (o rutas de cobranza)

Dim RutSnp As Recordset
Dim QryAux As QueryDef
Dim SnpAux As Recordset


Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hWnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long


Sub BCombo2(F As Form, Obj As Control, qTabla As String, Campo1 As String, Saco As String, Tipo As Integer, Filtro As String, Tabl As Recordset, Campo2, Clave)
    Obj.Tag = ""
    'Es igual a BCombo, pero muestra en la lista dos campos:
    'Campo1, Campo2 -- Clave es el tag
    If Left$(Trim(Obj.Text), 1) = "?" Then
        a = Mid$(Obj.Text, 2, Len(Trim(Obj.Text)))
        
        If Filtro = "" Then
            X = "Select [" & Campo1 & "], [" & Campo2 & "] from [" & qTabla & "] where [" & Campo1 & "] Like '" & a & "*'"
        Else
            X = "Select * from [" & qTabla & "] where [" & Campo1 & "] Like '" & a & "*'"
        End If
        
        Set rstCbo = DB.OpenRecordset(X)
        If rstCbo.RecordCount > 0 Then
        
            If Filtro <> "" Then
                rstCbo.Filter = Filtro
                Set rstCbo = rstCbo.OpenRecordset
            End If
            If rstCbo.RecordCount > 0 Then
                rstCbo.MoveLast: rstCbo.MoveFirst
            
                If rstCbo.RecordCount > 2000 Then
                    MsgBox "Más de 2000 posibilidades. Sea más específico.", 48
                    Obj.Text = ""
                    Obj.Tag = ""
                Else
                    Obj.Clear
        
                    rstCbo.MoveFirst
                    Do Until rstCbo.EOF
                        Obj.AddItem rstCbo(Campo1) & " " & rstCbo(Campo2)
                        rstCbo.MoveNext
                    Loop
                    SendKeys "{F4}", True
                End If
            Else
                Obj.Clear: Obj.Text = "": Obj.Tag = ""
            End If
        Else
            Obj.Clear: Obj.Text = "": Obj.Tag = ""
        End If
    Else
        X = "Select [" & Campo1 & "] & ' ' & [" & Campo2 & "] as CampoComp, [" & Clave & "] from [" & qTabla & "] where ([" & Campo1 & "] & ' ' & [" & Campo2 & "]) = '" & Obj.Text & "'"
        Set rstCbo = DB.OpenRecordset(X)
        If rstCbo.RecordCount > 0 Then
            rstCbo.MoveFirst
            Obj.Tag = rstCbo(Clave)
        End If
    End If
End Sub
Sub BorroFilaM(G As Control, ByVal F, nMat, nFil, nCol)
    'F = G.Row
    For i = F To nFil - 1
        For j = 0 To nCol - 1
            nMat(j, i) = nMat(j, i + 1)
        Next j
    Next i
    nFil = nFil - 1
    ReDim Preserve nMat(nCol, nFil)
    G.Refresh
End Sub

Sub ConectarImpMDB(xMDB As String)
    'Conecta la Base de Datos temporaria para reportes
    Set IM = OpenDatabase("C:\TMP\" & xMDB)
End Sub

Sub ConectarMDB(xMDB As String, xPWD As String)
    'Conecta la Base de Datos ( sólo MDB )
    DataPath = IIf(Right$(App.Path, 1) = "\", App.Path, App.Path & "\")
    RptPath = DataPath
    Set DB = OpenDatabase(DataPath & xMDB, False, False, ";PWD=" & xPWD)
End Sub
Sub ConectarSegMDB(xMDB As String, xPWD As String)
    'Conecta la Base de Datos de Seguridad
    Set SG = OpenDatabase(DataPath & "/Seguridad/" & xMDB, False, False, ";PWD=" & xPWD)
End Sub

Sub LeoDatosM(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean, nMat, ByVal nFil)
    'Es igual a LeoDatos pero le agrego los parámetros:
    '   <nMat> = nombre de la matriz
    '   <nFil> = nombre de la variable que contiene la cantidad de filas
    Dim rowsFetched%
    rowsFetched% = 0
    
    ' See if the grid is requesting data forward or backward:
    '   If ReadPriorRows = True, then the grid is requesting
    '   rows prior to the StartLocation (backward).
    '   If ReadPriorRows = False, then the grid is requesting
    '   rows after the StartLocation (forward).
    Dim incr%
    If ReadPriorRows Then
        incr% = -1      ' Reading data backward
    Else
        incr% = 1       ' Reading data forward
    End If

    ' StartLocation is a bookmark supplied by the grid to
    ' indicate which records the grid wants to read.
    ' If StartLocation is NULL, then data is requested either
    ' from the first row or the last row.
    Dim curRow%
    If IsNull(StartLocation) Then
        If ReadPriorRows Then
           curRow% = nFil - 1  ' Reading data from the last row
        Else
            curRow% = 0           ' Reading data from the first row
        End If
    Else
        ' Reading data starting from the row next (previous) to
        ' StartLocation
        curRow% = Val(StartLocation) + incr%
    End If

    Dim i%
    i% = 0

    While i% < RowBuf.RowCount
        If curRow% < 0 Or curRow% >= nFil Then
            ' No more data to read, return RowCount and exit.  Note
            ' that the grid does not need to know the total number of
            ' rows ahead of time.  This is an important concept because
            ' this enables the unbound grid to operate under a virtual
            ' mode (i.e., it can be used to display unlimited rows of
            ' data) for any data you wish to display.
            RowBuf.RowCount = rowsFetched%
            Exit Sub
        End If

        ' Return the row data to the grid through the Row Buffer
        ' (RowBuf) object.
        For Col% = 0 To UBound(nMat, 1)
            RowBuf.Value(i%, Col%) = nMat(Col%, curRow%)
        Next Col%

        ' Use the array row index as a bookmark and return it to
        ' the grid.
        RowBuf.Bookmark(i%) = curRow%

        curRow% = curRow% + incr%
        rowsFetched% = rowsFetched% + 1
        i% = i% + 1
    Wend

    ' Return the number of rows of data fetched
    RowBuf.RowCount = rowsFetched%
End Sub

Sub ConectarBugMDB(xMDB As String)
    'Conecta la Base de Datos para debugging
    DataPath = IIf(Right$(App.Path, 1) = "\", App.Path, App.Path & "\")
    Set BG = OpenDatabase(DataPath & xMDB)
End Sub


Sub EscriboDatosM(ByVal RowBuf As MSDBGrid.RowBuffer, WriteLocation As Variant, nMat, ByVal nCol)
    Dim Col%
    'Actualizar cada columna de la matriz de datos
    For Col% = 0 To nCol - 1
        'Sólo se actualizarán las columnas que han cambiado. De lo contrario, el valor se
        'establecerá a NULL
        If Not IsNull(RowBuf.Value(0, Col%)) Then
            nMat(Col%, WriteLocation) = RowBuf.Value(0, Col%)
        End If
    Next Col%
End Sub
Sub EscriboDatos(ByVal RowBuf As MSDBGrid.RowBuffer, WriteLocation As Variant)
    Dim Col%
    'Actualizar cada columna de la matriz de datos
    For Col% = 0 To mCols - 1
        'Sólo se actualizarán las columnas que han cambiado. De lo contrario, el valor se
        'establecerá a NULL
        If Not IsNull(RowBuf.Value(0, Col%)) Then
            Matriz(Col%, WriteLocation) = RowBuf.Value(0, Col%)
        End If
    Next Col%
End Sub


Sub BorroFechaL(C As Control)
    'Igual a BorroFecha pero con año largo
    C.Mask = "": C.Text = ""
    C.Mask = "99/99/9999"
End Sub
Sub BCombo(F As Form, Obj As Control, qTabla As String, Indice As String, Saco As String, Tipo As Integer, Filtro As String, Tabl As Recordset)
    'Modificado x Maru para VB 5.0
    Obj.Tag = ""
    If Tipo = 3 Then
        Tabl.Index = Indice
        Tabl.Seek "=", Trim(Obj.Text)
        If Tabl.NoMatch Then
        Else
            MsgBox "Existente. Código : " & Tabl(Saco), 48, "Registro duplicado"
            Obj.Text = ""
            Obj.Tag = ""
            Obj.SetFocus
        End If
        Exit Sub
    End If
    If Left$(Trim(Obj.Text), 1) = "?" And Tipo = 2 Then
        a = Mid$(Obj.Text, 2, Len(Trim(Obj.Text)))
        If Filtro = "" Then
            X = ("Select [" & Indice & "] from [" & qTabla & "] WHERE ([" & Indice & "] Like '" & a & "' & '*')")
        Else
            X = ("Select * from [" & qTabla & "] WHERE ([" & Indice & "] Like '" & a & "' & '*')")
        End If
        Set RutSnp = DB.OpenRecordset(X)
        If Filtro <> "" Then
            RutSnp.Filter = Filtro
            Set RutSnp = RutSnp.OpenRecordset
        End If
        If RutSnp.RecordCount > 0 Then
            If RutSnp.RecordCount > 500 Then
                MsgBox "Más de 500 posibilidades. Sea más específico.", 48
                Obj.Text = ""
                Obj.Tag = ""
            Else
                RutSnp.MoveLast: RutSnp.MoveFirst
                Obj.Clear
                For i = 1 To RutSnp.RecordCount
                    Obj.AddItem RutSnp(Indice)
                    If i <> RutSnp.RecordCount Then RutSnp.MoveNext
                Next i
                SendKeys "{F4}", True
            End If
        Else
            Obj.Clear
            Obj.Text = ""
            Obj.Tag = ""
        End If
    Else
        Tabl.Index = Indice
        Tabl.Seek "=", Trim(Obj.Text)
        If Tabl.NoMatch Then
            Obj.Text = ""
            Obj.Tag = ""
            SendKeys "{F4}", True
        Else
            Obj.Tag = Tabl(Saco)
        End If
    End If
End Sub


Sub BComboSG(F As Form, Obj As Control, qTabla As String, Indice As String, Saco As String, Tipo As Integer, Filtro As String, Tabl As Recordset)
    'Modificado x Maru para VB 5.0
    Obj.Tag = ""
    If Tipo = 3 Then
        Tabl.Index = Indice
        Tabl.Seek "=", Trim(Obj.Text)
        If Tabl.NoMatch Then
        Else
            MsgBox "Existente. Código : " & Tabl(Saco), 48, "Registro duplicado"
            Obj.Text = ""
            Obj.Tag = ""
            Obj.SetFocus
        End If
        Exit Sub
    End If
    If Left$(Trim(Obj.Text), 1) = "?" And Tipo = 2 Then
        a = Mid$(Obj.Text, 2, Len(Trim(Obj.Text)))
        If Filtro = "" Then
            X = ("Select [" & Indice & "] from [" & qTabla & "] WHERE ([" & Indice & "] Like '" & a & "' & '*')")
        Else
            X = ("Select * from [" & qTabla & "] WHERE ([" & Indice & "] Like '" & a & "' & '*')")
        End If
        Set RutSnp = SG.CreateQueryDef(X)
        If Filtro <> "" Then
            RutSnp.Filter = Filtro
            Set RutSnp = RutSnp.OpenRecordset
        End If
        If RutSnp.RecordCount > 0 Then
            If RutSnp.RecordCount > 500 Then
                MsgBox "Más de 500 posibilidades. Sea más específico.", 48
                Obj.Text = ""
                Obj.Tag = ""
            Else
                RutSnp.MoveLast: RutSnp.MoveFirst
                Obj.Clear
                For i = 1 To RutSnp.RecordCount
                    Obj.AddItem RutSnp(Indice)
                    If i <> RutSnp.RecordCount Then RutSnp.MoveNext
                Next i
                SendKeys "{F4}", True
            End If
        Else
            Obj.Clear
            Obj.Text = ""
            Obj.Tag = ""
        End If
    Else
        Tabl.Index = Indice
        Tabl.Seek "=", Trim(Obj.Text)
        If Tabl.NoMatch Then
            Obj.Text = ""
            Obj.Tag = ""
            SendKeys "{F4}", True
        Else
            Obj.Tag = Tabl(Saco)
        End If
    End If
End Sub







Sub Foco(Combo As Control)
    If Combo.Visible = True And Combo.Enabled = True And Combo.Text = "" And Combo.ListCount > 0 Then
        Combo.SetFocus
        SendKeys "{F4}", True
    End If
End Sub
Sub LeoDatos(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    ' DBGrid1 calls this routine each time it needs data.

    ' Keep track of how many rows have been provided by the
    ' programmer to the grid.
    Dim rowsFetched%
    rowsFetched% = 0
    
    ' See if the grid is requesting data forward or backward:
    '   If ReadPriorRows = True, then the grid is requesting
    '   rows prior to the StartLocation (backward).
    '   If ReadPriorRows = False, then the grid is requesting
    '   rows after the StartLocation (forward).
    Dim incr%
    If ReadPriorRows Then
        incr% = -1      ' Reading data backward
    Else
        incr% = 1       ' Reading data forward
    End If

    ' StartLocation is a bookmark supplied by the grid to
    ' indicate which records the grid wants to read.
    ' If StartLocation is NULL, then data is requested either
    ' from the first row or the last row.
    Dim curRow%
    If IsNull(StartLocation) Then
        If ReadPriorRows Then
           curRow% = mFils - 1  ' Reading data from the last row
        Else
            curRow% = 0           ' Reading data from the first row
        End If
    Else
        ' Reading data starting from the row next (previous) to
        ' StartLocation
        curRow% = Val(StartLocation) + incr%
    End If

    Dim i%
    i% = 0

    While i% < RowBuf.RowCount
        If curRow% < 0 Or curRow% >= mFils Then
            ' No more data to read, return RowCount and exit.  Note
            ' that the grid does not need to know the total number of
            ' rows ahead of time.  This is an important concept because
            ' this enables the unbound grid to operate under a virtual
            ' mode (i.e., it can be used to display unlimited rows of
            ' data) for any data you wish to display.
            RowBuf.RowCount = rowsFetched%
            Exit Sub
        End If

        ' Return the row data to the grid through the Row Buffer
        ' (RowBuf) object.
        For Col% = 0 To UBound(Matriz, 1)
            RowBuf.Value(i%, Col%) = Matriz(Col%, curRow%)
        Next Col%

        ' Use the array row index as a bookmark and return it to
        ' the grid.
        RowBuf.Bookmark(i%) = curRow%

        curRow% = curRow% + incr%
        rowsFetched% = rowsFetched% + 1
        i% = i% + 1
    Wend

    ' Return the number of rows of data fetched
    RowBuf.RowCount = rowsFetched%
End Sub


Sub Listado(Reporte As String, Rpt As Control)
    OutputDestination = 0
    Rpt.Destination = OutputDestination
    Rpt.ReportFileName = RptPath & Reporte & ".rpt"
    
    On Error GoTo ErrorHandler
    Rpt.Action = 1
    Exit Sub

ErrorHandler:
    MsgBox Error$
    Exit Sub
End Sub

Sub ListadoI(Reporte As String, Rpt As Control)
    OutputDestination = 1       'To Printer
    Rpt.Destination = OutputDestination
    Rpt.ReportFileName = RptPath & Reporte & ".rpt"
    
    On Error GoTo ErrorHandlerI
    Rpt.Action = 1
    Exit Sub

ErrorHandlerI:
    MsgBox Error$
    Exit Sub
End Sub


Sub Lleno(Tabla As Recordset, Combo As Control, Campo As String)
    Combo.Clear
    If Tabla.RecordCount > 0 Then
        'Combo.AddItem ""
        Tabla.MoveLast: Tabla.MoveFirst
        Do Until Tabla.EOF
            Combo.AddItem Tabla(Campo)
            Tabla.MoveNext
        Loop
    End If
End Sub


Sub LlenoF(Tabla As String, Combo As Control, Campo As String, Filtro As String)
    If Filtro = "" Then
        X = ("SELECT " & Campo & " FROM [" & Tabla & "]")
    Else
        X = ("SELECT * FROM [" & Tabla & "]")
    End If
    'Set Snp = DB.CreateSnapshot(X)
    Set Snp = DB.OpenRecordset(X)
    If Filtro <> "" Then
        Snp.Filter = Filtro
        'Set Snp = Snp.CreateSnapshot()
        Set Snp = Snp.OpenRecordset()
    End If

    Combo.Clear
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        Combo.AddItem ""
        For i = 1 To Snp.RecordCount
            Combo.AddItem Snp(Campo)
            If i <> Snp.RecordCount Then Snp.MoveNext
        Next i
    End If
End Sub

Sub EnviarMail(F As Form, EM As String)
    ShellExecute F.hWnd, vbNullString, "mailto:" + EM, vbNullString, vbNullString, vbNormalFocus
End Sub

Sub RenumeroM(G As Control, Colum, nMat, nFil, Inicio)
    For i = 0 To nFil - 1
        nMat(Colum, i) = i + Inicio
    Next i
    G.Refresh
End Sub

Sub SortGrid(xCol, ByVal nFils, ByVal nCols, nMat)
    'xCol = Columna a ordenar
    'nMat = nombre de la matriz a ordenar
    'nFils = cantidad de filas de la matriz origen
    'nCols = cantidad de columnas de la matriz origen

    'Matriz auxiliar de ordenamiento
    ReDim mAux(nCols + 1, nFils)
    
    'Paso la matriz original a la matriz auxiliar para ordenarla
    For F = 0 To nFils - 1      '?
        For C = 0 To nCols - 1  '?
            mAux(C, F) = nMat(C, F)
        Next C
    Next F
    
    'Nro. de columna auxiliar que le agrego a la matriz
    'para marcar el ítem como ya ordenado
    ColAux = nCols
    
    For Cuantas = nFils - 1 To 0 Step -1
        'Inicializo los máximos
        MaxItem = 0
        MaxFila = 0
            
        'Busco el máximo de la columna a ordenar
        For F = 0 To nFils - 1
            If mAux(xCol, F) >= MaxItem And mAux(ColAux, F) <> "X" Then
                MaxItem = mAux(xCol, F)
                MaxFila = F
            End If
        Next F
        
        'Coloco el máximo en la matriz original
        For C = 0 To nCols - 1  '?
            nMat(C, Cuantas) = mAux(C, MaxFila)
        Next C
        
        'Marco la fila como ordenada
        mAux(ColAux, MaxFila) = "X"
        
    Next Cuantas
End Sub



Sub Traigo(F As Form, Tabla As Recordset, Indice As String, ByVal Mando, d As String, Obj As Control)
    Tabla.Index = Indice
    Tabla.Seek "=", Trim(Mando)
    If Tabla.NoMatch Then
        Obj.Text = ""
        Obj.Tag = ""
    Else
        Obj.Text = Trim(Tabla(d))
        Obj.Tag = Trim(Mando)
    End If
End Sub


Sub Valido(F As Form, Tabla As Recordset, Indice As String, ByVal Mando, d As String, Obj As Control)
    EncontroVal = 0
    Tabla.Index = Indice
    Tabla.Seek "=", Trim(Mando)
    If Tabla.NoMatch Then
        Obj.Text = ""
        Obj.Tag = ""
        EncontroVal = 1
        Obj.SetFocus
    Else
        Obj.Text = Trim(Mando)
        Obj.Tag = Trim(Tabla(d))
        EncontroVal = 0
    End If
End Sub




Sub VerConfig()
    Nro = Format$(1358, "0,000.00")
    gbSepDec = Mid(Nro, 6, 1)
    gbSepMil = Mid(Nro, 2, 1)
End Sub


