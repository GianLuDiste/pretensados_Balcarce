Attribute VB_Name = "Rutinas"
Global EncontroVal As Integer
Dim Snp As Recordset
Dim TabP As Recordset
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

Sub BCombo(F As Form, Obj As Control, qTabla As String, Indice As String, Saco As String, Tipo As Integer, Filtro As String, Tabl As Recordset)
    'Modificado x Maru para VB 6.0
    Obj.Tag = ""
    If Left$(Trim(Obj.Text), 1) = "?" And Tipo = 2 Then
        A = Mid$(Obj.Text, 2, Len(Trim(Obj.Text)))
        If Filtro = "" Then
            x = ("Select [" & Indice & "] from [" & qTabla & "] WHERE ([" & Indice & "] Like '" & A & "' & '*')")
        Else
            x = ("Select * from [" & qTabla & "] WHERE ([" & Indice & "] Like '" & A & "' & '*')")
        End If
        Set Snp = DB.OpenRecordset(x)
        If Filtro <> "" Then
            Snp.Filter = Filtro
            Set Snp = Snp.OpenRecordset()
        End If
        If Snp.RecordCount > 0 Then
            If Snp.RecordCount > 500 Then
                MsgBox "Más de 500 posibilidades. Sea más específico.", 48
                Obj.Text = ""
                Obj.Tag = ""
            Else
                Snp.MoveLast: Snp.MoveFirst
                Obj.Clear
                Obj.AddItem ""
                For i = 1 To Snp.RecordCount
                    Obj.AddItem Snp(Indice)
                    If i <> Snp.RecordCount Then Snp.MoveNext
                Next i
                SendKeys "{F4}", True
            End If
        Else
            Obj.Clear
            Obj.Text = ""
            Obj.Tag = ""
        End If
    Else
        If Filtro = "" Then
            x = ("Select [" & Indice & "], [" & Saco & "] from [" & qTabla & "] WHERE ([" & Indice & "] Like '" & Obj.Text & "')")
        Else
            x = ("Select * from [" & qTabla & "] WHERE ([" & Indice & "] Like '" & Obj.Text & "')")
        End If
        Set Snp = DB.OpenRecordset(x)
        If Snp.RecordCount = 0 Then
            If Obj.Style = 0 Then
                Obj.Text = ""
            Else
                Obj.ListIndex = -1
            End If
            Obj.Tag = ""
            SendKeys "{F4}", True
        Else
            Obj.Tag = Snp(Saco)
        End If
    End If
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
           curRow% = nFil - 1     ' Reading data from the last row
        Else
            curRow% = 0           ' Reading data from the first row
        End If
    Else
        ' Reading data starting from the row next (previous) to StartLocation
        curRow% = Val(StartLocation) + incr%
    End If

    Dim i%
    i% = 0

    While i% < RowBuf.RowCount
        If curRow% < 0 Or curRow% >= nFil Then
            ' No more data to read, return RowCount and exit.  Note that the grid
            ' does not need to know the total number of rows ahead of time.
            ' This is an important concept because this enables the unbound grid
            ' to operate under a virtual mode (i.e., it can be used to display
            ' unlimited rows of data) for any data you wish to display.
            RowBuf.RowCount = rowsFetched%
            Exit Sub
        End If

        ' Return the row data to the grid through the Row Buffer (RowBuf) object.
        For Col% = 0 To UBound(nMat, 1)
            RowBuf.Value(i%, Col%) = nMat(Col%, curRow%)
        Next Col%

        ' Use the array row index as a bookmark and return it to the grid.
        RowBuf.Bookmark(i%) = curRow%

        curRow% = curRow% + incr%
        rowsFetched% = rowsFetched% + 1
        i% = i% + 1
    Wend

    ' Return the number of rows of data fetched
    RowBuf.RowCount = rowsFetched%
End Sub




Function Blancos(Texto As String, Largo As Integer) As String
    'Rellena con espacios a derecha hasta una longitud dada
    'Si supera, trunca
    'Si es nulo, retorna espacios
    If Texto <> "" Then
        x = Len(Texto)
        If x <= Largo Then
            esp = Largo - x
            Blancos = Texto & Space$(esp)
        End If
        If x > Largo Then
            Blancos = Left$(Texto, Largo)
        End If
    Else
        Blancos = Space$(Largo)
    End If
    Exit Function
End Function

Function BlancosIzq(Texto As String, Largo As Integer) As String
    'Rellena con espacios a izquierda hasta una longitud dada
    'Si supera, trunca lo que sobra a la derecha
    'Si es nulo, retorna espacios
    If Texto <> "" Then
        x = Len(Texto)
        If x <= Largo Then
            esp = Largo - x
            BlancosIzq = Space$(esp) & Texto
        End If
        If x > Largo Then
            BlancosIzq = Left$(Texto, Largo)
        End If
    Else
        BlancosIzq = Space$(Largo)
    End If
    Exit Function
End Function


Function Dia(fecha As String)
    Select Case Weekday(fecha)
        Case 1
        Dia = "DOMINGO"
        Case 2
        Dia = "LUNES"
        Case 3
        Dia = "MARTES"
        Case 4
        Dia = "MIERCOLES"
        Case 5
        Dia = "JUEVES"
        Case 6
        Dia = "VIERNES"
        Case 7
        Dia = "SABADO"
    End Select
End Function

Sub Foco(Combo As Control)
    If Combo.Visible = True And Combo.Enabled = True And Combo.Text = "" And Combo.ListCount > 0 Then
        Combo.SetFocus
        SendKeys "{F4}", True
    End If
End Sub

Sub Listado(Reporte As String, Rpt As Control)
    OutputDestination = 0
    Rpt.Destination = OutputDestination
    Rpt.ReportFileName = rptPath & Reporte & ".rpt"
    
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
    Rpt.ReportFileName = rptPath & Reporte & ".rpt"
    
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
        ' Combo.AddItem ""
        Tabla.MoveLast: Tabla.MoveFirst
        Do Until Tabla.EOF
            Combo.AddItem Tabla(Campo)
            Tabla.MoveNext
        Loop
    End If
End Sub

Sub LlenoF(Tabla As String, Combo As Control, Campo As String, Filtro As String)
    If Filtro = "" Then
        x = ("SELECT " & Campo & " FROM [" & Tabla & "]")
    Else
        x = ("SELECT * FROM [" & Tabla & "]")
    End If
    'Set Snp = DB.CreateSnapshot(X)
    Set Snp = DB.OpenRecordset(x)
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

Function Mes(fecha As String)
    Select Case Month(fecha)
        Case 1
        Mes = "Enero"
        Case 2
        Mes = "Febrero"
        Case 3
        Mes = "Marzo"
        Case 4
        Mes = "Abril"
        Case 5
        Mes = "Mayo"
        Case 6
        Mes = "Junio"
        Case 7
        Mes = "Julio"
        Case 8
        Mes = "Agosto"
        Case 9
        Mes = "Setiembre"
        Case 10
        Mes = "Octubre"
        Case 11
        Mes = "Noviembre"
        Case 12
        Mes = "Diciembre"
    End Select
End Function

Function qPermisos(ByVal Us, Mo As String)
    Set TabP = SG.OpenRecordset("PERMISOS")
    TabP.Index = "Clave"
    TabP.Seek "=", Us, Mo
    If TabP.NoMatch Then
        qPermisos = ""
    Else
        If IsNull(TabP("Permiso")) Then
            qPermisos = ""
        Else
            qPermisos = TabP("Permiso")
        End If
    End If
    TabP.Close
    Exit Function
End Function

Sub RutGral(Auto As Integer, Tabla As Recordset, Combo As Control, F As Form)
    Select Case Auto
    Case 1 'form1,combo1,mira la disco
        If Tabla("Discoteca") = 3 Then
            Combo.Tag = Tabla("codigo")
        Else
            Combo.Tag = ""
            Combo.Text = ""
            SendKeys "{f4}", True
        End If
    End Select
End Sub

Sub Traigo(F As Form, Tabla As String, Indice As String, ByVal Mando, d As String, Obj As Control)
    'Modificado para VB 6.0
    If VarType(Mando) = vbString Then
        x = "Select [" & Indice & "], [" & d & "] from [" & Tabla & "] where [" & Indice & "] = '" & Mando & "'"
    Else
        x = "Select [" & Indice & "], [" & d & "] from [" & Tabla & "] where [" & Indice & "] = " & Mando
    End If
    Set Snp = DB.OpenRecordset(x)
    If Snp.RecordCount > 0 Then
        Snp.MoveFirst
        Obj.Text = Trim(Snp(d))
        Obj.Tag = Trim(Mando)
    Else
        Obj.Text = ""
        Obj.Tag = ""
    End If
End Sub

Sub Valido(F As Form, Tabla As String, Indice As String, ByVal Mando, d As String, Obj As Control)
    'Modificado para VB 6.0
    EncontroVal = 0
    
    x = "Select [" & d & "], [" & Indice & "] from [" & Tabla & "] where [" & Indice & "] like '" & Mando & "'"
    Set Snp = DB.OpenRecordset(x)
    If Snp.RecordCount = 0 Then
        Obj.Text = ""
        Obj.Tag = ""
        EncontroVal = 1
        Obj.SetFocus
    Else
        Obj.Text = Trim(Mando)
        Obj.Tag = Trim(Snp(d))
        EncontroVal = 0
    End If
End Sub

