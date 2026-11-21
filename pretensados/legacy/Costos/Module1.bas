Attribute VB_Name = "Module1"
Global DB As Database
Global IM As Database
Global SG As Database

Global Matriz()
Global mFils
Global mCols

Global gbUser As String
Global gbNivel As Long
Global gbSepDec As String * 1

Global rptPath As String
Global dataPath As String
Sub VerConfig()
    Nro = Format$(1358, "0,000.00")
    gbSepDec = Mid(Nro, 6, 1)
    gbSepMil = Mid(Nro, 2, 1)
End Sub


Function ADecimal(Sep, Nro)
    If Sep = "." Then
        If InStr(1, Nro, ",") Then
            'strTemp = Replace(Nro, ",", ".")
            strTemp = Reemplazar(Nro, ",", ".")
        Else
            strTemp = Nro
        End If
    Else
        If InStr(1, Nro, ".") Then
            'strTemp = Replace(Nro, ".", ",")
            strTemp = Reemplazar(Nro, ".", ",")
        Else
            strTemp = Nro
        End If
    End If
    ADecimal = CDbl(strTemp)
End Function


Function APunto(Texto)
    If InStr(1, Texto, ",") Then
'        strTemp = Replace(Texto, ",", ".")
        strTemp = Reemplazar(Texto, ",", ".")
    Else
        strTemp = Texto
    End If
    APunto = strTemp
End Function





Function Reemplazar(Cadena, Buscar, CambiarX)
    EnTexto = Cadena
    LongCad = Len(EnTexto)
    For LC = 1 To LongCad
        Pos = InStr(1, EnTexto, Buscar)
        If Pos > 0 Then
            EnTexto = Left(EnTexto, Pos - 1) & CambiarX & Right(EnTexto, LongCad - Pos)
        End If
    Next LC
    Reemplazar = EnTexto
End Function

Function xxxxReplace(Cadena, Buscar, CambiarX, Optional o1, Optional o2, Optional o3, Optional o4)
    'la usaré para pasar a vb5
    xxxxReplace = Reemplazar(Cadena, Buscar, CambiarX)
End Function

