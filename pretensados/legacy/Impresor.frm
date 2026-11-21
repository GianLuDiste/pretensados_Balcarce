VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form Impresor 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Impresión de Documentos"
   ClientHeight    =   5685
   ClientLeft      =   1095
   ClientTop       =   1485
   ClientWidth     =   6780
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
   Icon            =   "Impresor.frx":0000
   LinkTopic       =   "Form2"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5685
   ScaleWidth      =   6780
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox Text10 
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
      Left            =   4440
      TabIndex        =   4
      Text            =   "0"
      Top             =   3240
      Width           =   375
   End
   Begin VB.CommandButton Command3D2 
      Appearance      =   0  'Flat
      Caption         =   "&Salir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   5400
      Picture         =   "Impresor.frx":058A
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   4320
      Width           =   975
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
      Height          =   975
      Left            =   4320
      Picture         =   "Impresor.frx":0B14
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   4320
      Width           =   975
   End
   Begin VB.ListBox List1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   840
      Left            =   2160
      TabIndex        =   10
      Top             =   720
      Width           =   2655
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
      Height          =   315
      Left            =   2160
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   2160
      Width           =   1695
   End
   Begin VB.TextBox Text7 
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
      Left            =   4440
      Locked          =   -1  'True
      TabIndex        =   6
      Text            =   "Text7"
      Top             =   3600
      Width           =   1695
   End
   Begin VB.TextBox Text6 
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
      Left            =   2160
      Locked          =   -1  'True
      TabIndex        =   5
      Text            =   "Text6"
      Top             =   3600
      Width           =   1695
   End
   Begin VB.TextBox Text5 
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
      Left            =   2160
      TabIndex        =   2
      Text            =   "Text5"
      Top             =   2880
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Enabled         =   0   'False
      Height          =   1095
      Left            =   480
      TabIndex        =   17
      Top             =   4200
      Width           =   3735
      Begin VB.TextBox Text9 
         Alignment       =   2  'Center
         ForeColor       =   &H00008000&
         Height          =   285
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   11
         Text            =   "Text9"
         Top             =   240
         Width           =   975
      End
      Begin VB.TextBox Text8 
         Alignment       =   2  'Center
         ForeColor       =   &H00008000&
         Height          =   285
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   12
         Text            =   "Text8"
         Top             =   600
         Width           =   975
      End
      Begin VB.TextBox Text4 
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         ForeColor       =   &H00000080&
         Height          =   285
         Left            =   3120
         Locked          =   -1  'True
         TabIndex        =   14
         Text            =   "Text4"
         Top             =   360
         Width           =   495
      End
      Begin VB.TextBox Text3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         ForeColor       =   &H00000080&
         Height          =   285
         Left            =   2350
         Locked          =   -1  'True
         TabIndex        =   13
         Text            =   "Text3"
         Top             =   360
         Width           =   495
      End
      Begin VB.Label Label10 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Deuda Nro."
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
         Left            =   240
         TabIndex        =   25
         Top             =   240
         Width           =   825
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "de"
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
         Left            =   2900
         TabIndex        =   19
         Top             =   360
         Width           =   180
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Imprimiendo"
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
         Left            =   240
         TabIndex        =   18
         Top             =   600
         Width           =   840
      End
   End
   Begin VB.TextBox Text2 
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
      Left            =   2160
      TabIndex        =   3
      Text            =   "Text2"
      Top             =   3240
      Width           =   1095
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      ForeColor       =   &H000000C0&
      Height          =   285
      Left            =   1290
      Locked          =   -1  'True
      TabIndex        =   9
      Text            =   "Text1"
      Top             =   240
      Width           =   735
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
      ForeColor       =   &H000000C0&
      Height          =   315
      Left            =   2160
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   2520
      Width           =   1695
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   0
      Top             =   0
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
   End
   Begin VB.Label Label12 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      Caption         =   "Copias"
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
      Left            =   3720
      TabIndex        =   27
      Top             =   3240
      Width           =   480
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      X1              =   480
      X2              =   6360
      Y1              =   1920
      Y2              =   1920
   End
   Begin VB.Label Label11 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Sucursal"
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
      TabIndex        =   26
      Top             =   2160
      Width           =   615
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Documento"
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
      TabIndex        =   24
      Top             =   2520
      Width           =   825
   End
   Begin VB.Label Label9 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "documentos pendientes de Impresión"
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
      Left            =   2160
      TabIndex        =   23
      Top             =   240
      Width           =   2640
   End
   Begin VB.Label Label8 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "al"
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
      Left            =   4080
      TabIndex        =   22
      Top             =   3600
      Width           =   120
   End
   Begin VB.Label Label7 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Se imprimirá desde el "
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
      TabIndex        =   21
      Top             =   3600
      Width           =   1530
   End
   Begin VB.Label Label6 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Cbtes. a Imprimir"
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
      TabIndex        =   20
      Top             =   2880
      Width           =   1155
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Próximo Nº Impreso"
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
      Top             =   3240
      Width           =   1380
   End
   Begin VB.Label Label5 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Existen"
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
      Left            =   570
      TabIndex        =   15
      Top             =   240
      Width           =   510
   End
End
Attribute VB_Name = "Impresor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Sucu As Recordset
Dim Impre As Recordset
Dim qCant As QueryDef
Dim sCant As Recordset
Dim Fact As Recordset
Dim Qry As QueryDef
Dim Snp As Recordset

Dim Renglon As Integer
Dim Salto As Integer
Dim SaltoDe As Integer
Dim NroR As String

Dim Permiso As String
Private Sub ActCont()
    Sucu.Index = "Codigo"
    Sucu.Seek "=", Combo2.Tag
    If Not Sucu.NoMatch Then
        Prx = Val(Text8)
        Sucu.Edit
        Select Case Combo1.Text
        Case "FA A"
            Sucu("FacA") = Prx
        Case "FA B"
            Sucu("FacB") = Prx
        Case "FA X"
            Sucu("FacX") = Prx
        Case "NC A"
            Sucu("NCA") = Prx
        Case "NC B"
            Sucu("NCB") = Prx
        Case "NC X"
            Sucu("NCX") = Prx
        Case "ND A"
            Sucu("NDA") = Prx
        Case "ND B"
            Sucu("NDB") = Prx
        Case "ND X"
            Sucu("NDX") = Prx
        End Select
        Sucu.Update
        Text8 = Val(Text8) + 1
    End If
End Sub

Sub Cabecera()
    Impre("0") = Snp("Nro-Int") & " / " & Format(Text8, "00000000")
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
    End If
    If SaltoDe = 1 Then Impre("20") = "TRANSPORTE DE " & Combo2 & "-" & Format(Val(Text8) - 1, "00000000")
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

Sub Renglones()
    'Largo = Len(Trim(Snp("Detalle")))      Y si no cabe?
    Impre("7") = Snp("SumaDeCantidad")
    If Not IsNull(Snp("Detalle")) Then Impre("8") = Snp("Detalle")
    If Not IsNull(Snp("Identificacion")) Then Impre("9") = Snp("Identificacion")
    Impre("10") = APunto(Snp("IF.Importe-Neto"), gbSepDec)
    Impre("11") = APunto(Snp("TotIt"), gbSepDec)
    If Not IsNull(Snp("PrimeroDeNumero")) Then
        If Val(Snp("PrimeroDeNumero")) > 0 Then
            choclo = Trim(Snp("PrimeroDeNumero")) & " - "
            n = InStr(NroR, choclo)
            If n = 0 Then NroR = NroR & choclo
        End If
    End If
End Sub


Private Sub Combo1_GotFocus()
    Foco Combo1
End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Set qCant = DB.QueryDefs("Documentos a imprimir")
        qCant!Do = Left(Combo1.Text, 2)
        qCant!Le = Right(Combo1.Text, 1)
        Set sCant = qCant.OpenRecordset()
        If sCant.RecordCount > 0 Then
            sCant.MoveLast: sCant.MoveFirst
            Text1 = sCant.RecordCount: Text5 = sCant.RecordCount
            Text9 = sCant("Nro-Int")
            '-----------------------
            Sucu.Index = "Codigo"
            Sucu.Seek "=", Combo2.Tag
            If Not Sucu.NoMatch Then
                Select Case Combo1.Text
                    Case "FA A"
                        Prox = Sucu("FacA")
                    Case "FA B"
                        Prox = Sucu("FacB")
                    Case "FA X"
                        Prox = Sucu("FacX")
                    Case "NC A"
                        Prox = Sucu("NCA")
                    Case "NC B"
                        Prox = Sucu("NCB")
                    Case "NC X"
                        Prox = Sucu("NCX")
                    Case "ND A"
                        Prox = Sucu("NDA")
                    Case "ND B"
                        Prox = Sucu("NDB")
                    Case "ND X"
                        Prox = Sucu("NDX")
                End Select
                Prox = Prox + 1
                Text2 = Format(Prox, "00000000")
                Text5.SetFocus
            Else
                Text1 = 0: Text9 = 0: Text5 = 0
                Command3D1.Enabled = False
                MsgBox "Sucursal inexistente!", vbExclamation
            End If
        Else
            Text1 = 0: Text9 = 0: Text5 = 0
            Command3D1.Enabled = False
            MsgBox "Nada para Imprimir!", vbExclamation
        End If
    End If
End Sub




Private Sub Combo2_GotFocus()
    Foco Combo2
End Sub

Private Sub Combo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo2, "Sucursales", "Descripcion", "Codigo", 2, "", Sucu
        If Combo2.Tag <> "" Then Combo1.SetFocus
    End If
End Sub


Private Sub Command3D1_Click()
    If InStr(Permiso, "I") = 0 Then
        MsgBox "No tiene autorización para Imprimir", vbCritical
        Exit Sub
    End If

'    On Error GoTo Fuiste
    Text4 = Text5
    Frame1.Visible = True
    sCant.MoveFirst
    For k = 1 To Val(Text5)
        Text3 = k
        Imprimo
        If k <> sCant.RecordCount Then sCant.MoveNext
    Next k
    MsgBox "Impresión finalizada.", vbInformation
    Unload Me
    Exit Sub

Fuiste:
    MsgBox Error$
End Sub

Private Sub Command3D2_Click()
    Unload Me
End Sub



Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Consultar", vbCritical
        Unload Me
    Else
        Combo2.SetFocus
    End If
End Sub

Private Sub Form_Load()
    Limpio
    Set Fact = DB.OpenRecordset("Facturas")
    Set Impre = IM.OpenRecordset("Impresion")
    Set Sucu = DB.OpenRecordset("Sucursales")
    Lleno Sucu, Combo2, "Descripcion"
    
    'Set qCant = DB.QueryDefs("Documentos Pdtes")
    'Set sCant = qCant.openrecordset()
    Set sCant = DB.OpenRecordset("Documentos Pdtes")
    CUCU = 0
    If sCant.RecordCount > 0 Then
        sCant.MoveLast: sCant.MoveFirst
        For iq = 1 To sCant.RecordCount
            List1.AddItem "    ( " & BlancosIzq(sCant("CuentaDeDoc"), 4) & " )     " & sCant("Doc") & "  " & sCant("Letra")
            CUCU = CUCU + sCant("CuentaDeDoc")
            If iq <> sCant.RecordCount Then sCant.MoveNext
        Next iq
        sCant.Close
        Text1 = CUCU
    Else
        Text1 = 0: Text9 = 0: Text5 = 0
        Command3D1.Enabled = False
        MsgBox "Nada para Imprimir!", 16
    End If
   
    Combo1.AddItem "FA A": Combo1.AddItem "FA B": Combo1.AddItem "FA X"
    Combo1.AddItem "NC A": Combo1.AddItem "NC B": Combo1.AddItem "NC X"
    Combo1.AddItem "ND A": Combo1.AddItem "ND B": Combo1.AddItem "ND X"
    
    Permiso = qPermisos(ByVal gbNivel, "FAC07")
End Sub

Private Sub Imprimo()
    On Error GoTo AltoImpre
    Renglon = 0
    
    Select Case Combo1.Text
    Case "FA A"
        qReporte = "FacturaA"
    Case "FA B"
        qReporte = "FacturaB"
    Case "FA X"
        qReporte = "FacturaX"
    Case "NC A"
        qReporte = "NCredA"
    Case "NC B"
        qReporte = "NCredB"
    Case "NC X"
        qReporte = "NCredX"
    Case "ND A"
        qReporte = "NDebA"
    Case "ND B"
        qReporte = "NDebB"
    Case "ND X"
        qReporte = "NDebX"
    End Select
    
    IM.Execute "Delete * from IMPRESION"
    Salto = 0: SaltoDe = 0
    Set Qry = DB.QueryDefs("Impresion Factura")
    Qry!Nro = Val(Text9)
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    
    PrimeraFA = Val(Text8)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        If Renglon > 12 Then
            Salto = 1
        End If
        Do Until Snp.EOF
            'Salto de hoja
            If Renglon > 12 Then
                Salto = 1
                Impre.MoveLast
                Impre.Edit
                Impre("21") = "TRANSPORTE A " & Combo2 & "-" & Format(Val(Text8) + 1, "00000000")
                Impre.Update
                For cop = 1 To Val(Text10)
                    ListadoI Format$(qReporte), CrystalReport1
                Next cop
                IM.Execute "Delete * from IMPRESION"
                '-----------------------------------
                ActCont
                'Incremento Nro. FA
                Text8 = Val(Text8) + 1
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
        GraboNro Text9.Text, PrimeraFA
        ActCont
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
        For cop = 1 To Val(Text10)
            ListadoI Format$(qReporte), CrystalReport1
        Next cop
    Else
        MsgBox "Documento inexistente", vbCritical
    End If
    Exit Sub
    
AltoImpre:
    MsgBox Error$
End Sub
Private Sub Limpio()
    NroR = ""
    Frame1.Visible = False
    Text1 = "": Text2 = "": Text3 = "": Text4 = "": Text5 = "": Text6 = "": Text7 = "": Text8 = "": Text9 = "": Text10 = ""
    Text10 = ""
End Sub




Private Sub Text10_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text10) Then
            If Val(Text10) >= 0 Then
                If Command3D1.Enabled = True Then Command3D1.SetFocus
            Else
                Text10 = ""
            End If
        Else
            Text10 = ""
        End If
    End If
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text2 = "" Then Exit Sub
        If Text2 = 0 Then Exit Sub
        If Not IsNumeric(Text2) Then
            Text2 = "": Exit Sub
        End If
        
        Text2 = Format(Text2, "00000000")
        Fact.Index = "L+S+Nro"
        Fact.Seek "=", Left(Combo1.Text, 2), Right(Combo1.Text, 1), Combo2.Tag, Text2
        If Not Fact.NoMatch Then
            MsgBox "Factura ya impresa. Nº interno = " & Fact("Nro-Int"), vbExclamation
            Text2 = ""
        Else
            Text6 = Combo2 & "-" & Text2
            Text7 = Combo2 & "-" & Format((Val(Text2) + Val(Text5)) - 1, "00000000")
            Text8 = Text2
            Text10.SetFocus
        End If
    End If
End Sub


Private Sub Text5_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text5 = "" Then Exit Sub
        If Text5 = 0 Then Exit Sub
        If Not IsNumeric(Text5) Then
            Text5 = ""
            Exit Sub
        Else
            If Val(Text5) > Val(Text1) Then
                MsgBox Text1 & " documentos pendientes !", 48
                Text5 = ""
            Else
                Text10 = Text5
                Text2.SetFocus
            End If
        End If
    End If
End Sub


