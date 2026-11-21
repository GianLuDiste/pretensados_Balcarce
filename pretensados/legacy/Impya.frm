VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form ImpYa 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Impresión de Facturas"
   ClientHeight    =   2025
   ClientLeft      =   885
   ClientTop       =   2640
   ClientWidth     =   5400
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
   Icon            =   "Impya.frx":0000
   LinkTopic       =   "Form2"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2025
   ScaleWidth      =   5400
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command3D2 
      Appearance      =   0  'Flat
      Caption         =   "&Imp. ahora"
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
      Left            =   4200
      Picture         =   "Impya.frx":058A
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   120
      Width           =   1095
   End
   Begin VB.Frame Panel3D3 
      Height          =   1935
      Left            =   120
      TabIndex        =   6
      Top             =   0
      Width           =   3975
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
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3240
         TabIndex        =   3
         Text            =   "0"
         Top             =   1200
         Width           =   375
      End
      Begin VB.ComboBox Combo2 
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
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   2640
         Locked          =   -1  'True
         Sorted          =   -1  'True
         TabIndex        =   1
         Text            =   "Combo2"
         Top             =   600
         Width           =   975
      End
      Begin VB.TextBox IntText2 
         Alignment       =   2  'Center
         ForeColor       =   &H00000080&
         Height          =   255
         Left            =   1440
         TabIndex        =   2
         Text            =   "0"
         Top             =   1200
         Width           =   1095
      End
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
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   840
         Locked          =   -1  'True
         Sorted          =   -1  'True
         TabIndex        =   0
         Text            =   "Combo1"
         Top             =   600
         Width           =   735
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Copias:"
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
         Left            =   2640
         TabIndex        =   10
         Top             =   1200
         Width           =   525
      End
      Begin VB.Label Label3 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo :"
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
         TabIndex        =   7
         Top             =   600
         Width           =   405
      End
      Begin VB.Label Label5 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Sucursal :"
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
         Left            =   1800
         TabIndex        =   9
         Top             =   600
         Width           =   705
      End
      Begin VB.Label Label6 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Nº a Imprimir :"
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
         TabIndex        =   8
         Top             =   1200
         Width           =   975
      End
   End
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Caption         =   "Imp. &luego"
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
      Left            =   4200
      Picture         =   "Impya.frx":0F8C
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   1080
      Width           =   1095
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   0
      Top             =   0
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
   End
End
Attribute VB_Name = "ImpYa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Sucur As Recordset
Dim Fact As Recordset
Dim Snp As Recordset
Dim Qry As QueryDef
Dim Impre As Recordset
Dim NroR As String
Private Sub Combo1_GotFocus()
    Foco Combo1
End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Combo1.Text = "" Then
            Combo1.SetFocus
        Else
            Combo2.SetFocus
        End If
    End If
End Sub

Private Sub Combo2_GotFocus()
    Foco Combo2
End Sub


Private Sub Combo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo2, "Sucursales", "DESCRIPCION", "CODIGO", 2, "", Sucur '<<<
        If Combo2.Tag <> "" Then UltFac
    End If
End Sub


Private Sub Command3D1_Click()
    Unload Me
End Sub

Private Sub Command3D2_Click()
    EncontroVal = 0
    ValidoDatos
    If EncontroVal = 0 Then Imprimo
    Unload Me
End Sub

Private Sub Form_Activate()
    Combo2_KeyPress (13)
    IntText2.SetFocus
End Sub

Private Sub Form_Initialize()

End Sub

Private Sub Form_Load()
    Set Fact = DB.OpenRecordset("FACTURAS")
        Fact.Index = "Nro-Int"
    Set Sucur = DB.OpenRecordset("SUCURSALES")
        Sucur.Index = "Codigo"
    Set Impre = IM.OpenRecordset("IMPRESION")
    Limpio
    Combo1.AddItem "A": Combo1.AddItem "B": Combo1.AddItem "X"
    Lleno Sucur, Combo2, "Descripcion"
End Sub

Private Sub Imprimo()
    Command3D2.Enabled = False
    Renglon = 0
    Select Case Combo1.Text
    Case "A"
        qReporte = "FacturaA"
    Case "B"
        qReporte = "FacturaB"
    Case "X"
        qReporte = "FacturaX"
    End Select
    
    IM.Execute "Delete * from IMPRESION"
    Salto = 0: SaltoDe = 0
    Set Qry = DB.QueryDefs("Impresion Factura")
    Qry!Nro = gDeuda
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    
    PrimeraFA = Val(IntText2)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        If Renglon > 12 Then Salto = 1
        Do Until Snp.EOF
            'Salto de hoja
            If Renglon > 12 Then
                Salto = 1
                Impre.MoveLast
                Impre.Edit
                Impre("21") = "TRANSPORTE A " & Combo2 & "-" & Format(Val(IntText2) + 1, "00000000")
                Impre.Update
                For cop = 1 To Val(Text1)
                    ListadoI Format$(qReporte), CrystalReport1
                Next cop
                IM.Execute "Delete * from IMPRESION"
                '------------------------------------
                'Esto lo saco, para que en la FA quede en N° de la primera hoja
                'GraboNro(gDeuda, IntText2)
                ActCont
                'Incremento Nro. FA
                IntText2 = Val(IntText2) + 1
                '------------------------------------
                Renglon = 0
                SaltoDe = 1
                Salto = 0
            End If
            '--------------------
            Renglon = Renglon + 1
            Impre.AddNew
            Cabecera
            Renglones
            Impre.Update
            '--------------------
            Snp.MoveNext
        Loop
        'Le grabo como Nro. al de la primera hoja
        GraboNro gDeuda, PrimeraFA
        ActCont
        '-----------
        'Nro. Remito
        If NroR <> "" Then
            If Right(NroR, 1) = "-" Then NroR = Left(NroR, Len(NroR) - 1)
            Impre.MoveFirst
            Do Until Impre.EOF
                Impre.Edit
                Impre("17") = NroR
                Impre.Update
                Impre.MoveNext
            Loop
        End If
        '-----------
        For cop = 1 To Val(Text1)
            ListadoI Format$(qReporte), CrystalReport1
        Next cop
    Else
        MsgBox "Documento inexistente", vbCritical
    End If
End Sub
Private Sub ActCont()
    Sucur.Index = "Codigo"
    Sucur.Seek "=", Combo2.Tag
    If Not Sucur.NoMatch Then
        Prx = Val(IntText2)
        Sucur.Edit
        Select Case Combo1.Text
            Case "A"
            Sucur("FacA") = Prx
            Case "B"
            Sucur("FacB") = Prx
            Case "X"
            Sucur("FacX") = Prx
        End Select
        Sucur.Update
    End If
End Sub



Private Sub GraboNro(NInt, NImp)
    Fact.Index = "Nro-Int"
    Fact.Seek "=", NInt
    If Not Fact.NoMatch Then
        Fact.Edit
        Fact("Nro-Fac") = Format(NImp, "00000000")
        Fact.Update
    End If
End Sub
Sub Cabecera()
    Impre("0") = Snp("Nro-Int") & " / " & Format(IntText2, "00000000")
    Impre("1") = Snp("D")
    Impre("2") = Snp("M")
    Impre("3") = Snp("A")
    Impre("4") = Snp("Razon-Social")
    Impre("5") = Snp("Direccion")
    Impre("6") = Snp("Cuit")
    Impre("16") = Trim(Snp("Descripcion")) & " (" & Snp("Cod-Postal") & ")"
    If Salto = 0 Then
        Impre("12") = APunto(Snp("Importe-Total"), gbSepDec)
        Impre("13") = APunto(Snp("Porc-Iva"), gbSepDec)
        Impre("14") = APunto(Snp("Importe-Iva"), gbSepDec)
        Impre("15") = APunto(Snp("Facturas.Importe-Neto"), gbSepDec)
        Impre("18") = APunto(Snp("Porc-IIBB"), gbSepDec)
        Impre("19") = APunto(Snp("Importe-IIBB"), gbSepDec)
        Impre("22") = APunto(Snp("Importe-Total") + Snp("Importe-IIBB"), gbSepDec)
    End If
    If SaltoDe = 1 Then Impre("20") = "TRANSPORTE DE " & Combo2 & "-" & Format(Val(IntText2) - 1, "00000000")
End Sub

Sub Renglones()
    Impre("7") = APunto(Snp("SumaDeCantidad"), gbSepDec)
    Impre("8") = Snp("Detalle")
    Impre("9") = Snp("Identificacion")
    Impre("10") = APunto(Snp("IF.Importe-Neto"), gbSepDec)
    Impre("11") = APunto(Snp("TotIt"), gbSepDec)
    '----------
    If Not IsNull(Snp("PrimeroDeNumero")) Then
        If Val(Snp("PrimeroDeNumero")) > 0 Then
            choclo = Trim(Snp("PrimeroDeNumero")) & " - "
            n = InStr(NroR, choclo)
            If n = 0 Then NroR = NroR & choclo
        End If
    End If
End Sub

Private Sub IntText2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sucur.Index = "Codigo"
        Sucur.Seek "=", Combo2.Tag
        If Sucur.NoMatch Then
            MsgBox "Sucursal inexistente", 16
         '   Combo2.SetFocus
            Exit Sub
        Else
            Select Case Combo1.Text
                Case "A"
                    Num = Sucur("FacA")
                Case "B"
                    Num = Sucur("FacB")
                Case "X"
                    Num = Sucur("FacX")
                Case Else
                    'Combo1.SetFocus
                    MsgBox "Tipo de factura erróneo", vbCritical
                    Exit Sub
            End Select
            
            If Val(IntText2) <= Num Then
                MsgBox "Nro. de comprobante ya impreso. Traigo próximo y verifique", 16
                UltFac
                IntText2.SetFocus
                Exit Sub
            Else
                If Val(IntText2) > Val(Num) + 1 Then
                    r = MsgBox("Nro. de comprobante no consecutivo!!! ¿Confirma?", 36)
                    If r <> 6 Then
                        IntText2.SetFocus
                        Exit Sub
                    Else
                        Text1.SetFocus
                    End If
                Else
                    Text1.SetFocus
                End If
            End If
        End If
    End If
End Sub

Private Sub Limpio()
    NroR = ""
    Text1 = ""
    IntText2.Text = 0
    Command3D2.Enabled = True
End Sub

Private Sub UltFac()
    Sucur.Index = "Codigo"
    Sucur.Seek "=", Combo2.Tag
    If Sucur.NoMatch Then
        MsgBox "Sucursal inexistente", 16
        'Combo2.SetFocus
    Else
        Select Case Combo1.Text
            Case "A"
                IntText2 = Sucur("FacA") + 1
            Case "B"
                IntText2 = Sucur("FacB") + 1
            Case "X"
                IntText2 = Sucur("FacX") + 1
            Case Else
                ' Combo1.SetFocus
                MsgBox "Tipo de factura erróneo", vbCritical
                Exit Sub
        End Select
        IntText2.SetFocus
    End If
End Sub

Private Sub ValidoDatos()
    'Miro correlatividad
    Sucur.Index = "Codigo"
    Sucur.Seek "=", Combo2.Tag
    If Sucur.NoMatch Then
        EncontroVal = 1
      '  Combo2.SetFocus
        MsgBox "Sucursal inexistente", vbCritical
        Exit Sub
    Else
        Select Case Combo1.Text
            Case "A"
                Num = Sucur("FacA")
            Case "B"
                Num = Sucur("FacB")
            Case "X"
                Num = Sucur("FacX")
            Case Else
               ' Combo1.SetFocus
                MsgBox "Tipo de factura erróneo", vbCritical
                Exit Sub
        End Select

        If Val(IntText2) <= Val(Num) Then
            EncontroVal = 1
            MsgBox "Nro. de Comprobante ya impreso. Traigo próximo y verifique", 16
            UltFac
            IntText2.SetFocus
            Exit Sub
        Else
            If Val(IntText2) > Val(Num) + 1 Then
                r = MsgBox("Nro. de Comprobante no consecutivo !!! ¿Confirma?", 36)
                If r <> 6 Then
                    EncontroVal = 1
                    IntText2.SetFocus
                    Exit Sub
                End If
            End If
        End If
    End If
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text1) Then
            If Val(Text1) >= 0 Then
                Command3D2.SetFocus
            Else
                Text1 = ""
            End If
        Else
            Text1 = ""
        End If
    End If
End Sub


