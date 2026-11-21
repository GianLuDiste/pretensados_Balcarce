Attribute VB_Name = "Funciones"
Function Reemplazar(Cadena, Buscar, CambiarX)
    EnTexto = Cadena
    LongCad = Len(EnTexto)
    For lc = 1 To LongCad
        Pos = InStr(1, EnTexto, Buscar)
        If Pos > 0 Then
           ' EnTexto = Left(EnTexto, Pos - 1) & CambiarX & Right(EnTexto, LongCad - Pos)
            EnTexto = Left(EnTexto, Pos - 1) & CambiarX & Right(EnTexto, LongCad - Pos - Len(Buscar) + 1)
        End If
    Next lc
    Reemplazar = EnTexto
End Function

Function ADecimal(gbSepDec, Nro)
    'Recibe un número y lo convierte a formato decimal
    'con su correspondiente símbolo separador
    
    'Si el separador decimal es .
    If gbSepDec = "." Then
        'Si tiene ,
        Pos = InStr(Nro, ",")
        If Pos > 0 Then
            'la reemplazo por .
            Mid(Nro, Pos, 1) = "."
        End If
    Else
        'Si tiene .
        Pos = InStr(Nro, ".")
        If Pos > 0 Then
            'lo reemplazo por ,
            Mid(Nro, Pos, 1) = ","
        End If
    End If
    ADecimal = Format(Nro, "Fixed")
End Function

Function APunto(xNro, xSep)
    'Convierte un nro. a formato con separador decimal punto
    'Se utiliza x Crystal Reports, que no reconoce la coma como sep dec
    'xNro = Número a convertir

    If IsNull(xNro) Then xNro = 0
    If xSep = "." Then
        'Está Ok. No hace nada
        APunto = xNro
    Else
        'xN = Replace(xNro, ".", "*")
        xN = Replace(xNro, ".", "?")
        xN = Replace(xN, ",", ".")
        'xN = Replace(xN, "*", ",")
        xN = Replace(xN, "?", ",")
    
        APunto = xN
    End If
End Function

Function PrimDia(M, y)
    'M = Month ; Y = Year
    M = Format(M, "00")
    y = Format(y, "0000")
    d = "01"
    PrimDia = d & "/" & M & "/" & y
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

Function Blancos(Texto As String, Largo As Integer) As String
    'Rellena con espacios a derecha hasta una longitud dada
    'Si supera, trunca
    'Si es nulo, retorna espacios
    If Texto <> "" Then
        X = Len(Texto)
        If X <= Largo Then
            esp = Largo - X
            Blancos = Texto & Space$(esp)
        End If
        If X > Largo Then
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
        X = Len(Texto)
        If X <= Largo Then
            esp = Largo - X
            BlancosIzq = Space$(esp) & Texto
        End If
        If X > Largo Then
            BlancosIzq = Left$(Texto, Largo)
        End If
    Else
        BlancosIzq = Space$(Largo)
    End If
    Exit Function
End Function

Function UltDia(M, y)
    'M = Month ; Y = Year
    M = Format(M, "00")
    y = Format(y, "0000")
    D1 = "01"
    PrimerDia = D1 & "/" & M & "/" & y
    UltDia = DateAdd("m", 1, PrimerDia) - 1
End Function


