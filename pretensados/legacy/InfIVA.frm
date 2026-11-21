VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form InfIVA 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Informe de I.V.A."
   ClientHeight    =   2115
   ClientLeft      =   1785
   ClientTop       =   3570
   ClientWidth     =   5940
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
   Icon            =   "InfIVA.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2115
   ScaleWidth      =   5940
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Height          =   495
      Left            =   240
      TabIndex        =   7
      Top             =   1320
      Width           =   2655
      Begin VB.OptionButton Option2 
         Caption         =   "Ventas"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1560
         TabIndex        =   9
         Top             =   120
         Width           =   1095
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Compras"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   360
         TabIndex        =   8
         Top             =   120
         Width           =   975
      End
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Totalizado"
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
      Height          =   255
      Left            =   3720
      TabIndex        =   6
      Top             =   480
      Width           =   1575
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
      Left            =   4440
      Picture         =   "InfIVA.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1125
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
      Height          =   615
      Left            =   3360
      Picture         =   "InfIVA.frx":09CC
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   1125
      Width           =   975
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   300
      Left            =   1800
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
      Left            =   1800
      TabIndex        =   5
      Top             =   855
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
      Left            =   600
      TabIndex        =   2
      Top             =   855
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
      Left            =   600
      TabIndex        =   3
      Top             =   495
      Width           =   915
   End
End
Attribute VB_Name = "InfIVA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Qry As QueryDef
Dim Snp As Recordset
Dim Impre As Recordset
Private Sub Command3D1_Click()
    EncontroVal = 0
    ValidoDatos
    If EncontroVal = 0 Then Imprimo
End Sub

Private Sub Command3D2_Click()
    Limpio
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
                    Command3D1.SetFocus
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
    Limpio
End Sub

Private Sub Imprimo()
    IM.Execute "DELETE * FROM IMPRESION"
    
    If Option2.Value = True Then
        titulo = " - Ventas"
        If Check1.Value = 0 Then
            xSQL = "SELECT FACTURAS.[NRO-INT], CLIENTES.[RAZON-SOCIAL], FACTURAS.FECHA, Facturas.DOC, " _
                & "Facturas.LETRA, Facturas.SUCURSAL, Facturas.[NRO-FAC], Facturas.[IMPORTE-IVA], IIf([DOC]='NC',[IMPORTE-IVA]*(-1),[IMPORTE-IVA]) AS ImpI " _
                & "FROM FACTURAS LEFT JOIN CLIENTES ON FACTURAS.CLIENTE = CLIENTES.CODIGO " _
                & "Where datevalue(Facturas.fecha) >= datevalue(' " & DateText1.Text & "') And datevalue(Facturas.fecha) <= datevalue('" & DateText2.Text & "') And Facturas.[IMPORTE-IVA] > 0 " _
                & "ORDER BY FACTURAS.LETRA, FACTURAS.SUCURSAL, FACTURAS.[NRO-FAC]"
            Set Snp = DB.OpenRecordset(xSQL)
            If Snp.RecordCount <> 0 Then
                Snp.MoveFirst
                Do Until Snp.EOF
                    Impre.AddNew
                    Impre("0") = titulo
                    Impre("1") = Snp("Razon-Social")
                    Impre("2") = Snp("Fecha")
                    Impre("3") = Snp("Doc") & " " & Snp("Letra") & " " & Format(Snp("Sucursal"), "0000") & "-" & Format(Snp("Nro-Fac"), "00000000")
                    Impre("4") = APunto(Snp("ImpI"), gbSepDec)
                    Impre("5") = DateText1
                    Impre("6") = DateText2
                    Impre("7") = Snp("Nro-Int")
                    Impre.Update
                    Snp.MoveNext
                Loop
            End If
        Else
            xSQL = "SELECT Sum(IIf([FACTURAS]![DOC]='NC',[FACTURAS]![IMPORTE-IVA]*(-1),[FACTURAS]![IMPORTE-IVA])) AS ImpI " _
                & "FROM FACTURAS " _
                & "WHERE datevalue(FECHA) >= datevalue('" & DateText1.Text & "') And datevalue(FECHA) <= datevalue('" & DateText2.Text & "')"
            Set Snp = DB.OpenRecordset(xSQL)
            If Snp.RecordCount <> 0 Then
                Snp.MoveFirst
                Do Until Snp.EOF
                    Impre.AddNew
                    Impre("0") = titulo
                    Impre("4") = APunto(Snp("ImpI"), gbSepDec)
                    Impre("5") = DateText1
                    Impre("6") = DateText2
                    Impre.Update
                    Snp.MoveNext
                Loop
            End If
        End If
    Else
        titulo = " - Compras"
        If Check1.Value = 0 Then
            xSQL = "SELECT [FACTURAS PRV].[NRO-INT], PROVEEDORES.[RAZON-SOCIAL], [FACTURAS PRV].FECHA, [FACTURAS PRV].doc, " _
                & "[FACTURAS PRV].LETRA, [FACTURAS PRV].SUCURSAL, [FACTURAS PRV].[NRO-FAC], [FACTURAS PRV].[IMPORTE-IVA], IIf([DOC]='NCP',[IMPORTE-IVA]*(-1),[IMPORTE-IVA]) AS ImpI  " _
                & "FROM [FACTURAS PRV] LEFT JOIN PROVEEDORES ON [FACTURAS PRV].PROVEEDOR = PROVEEDORES.CODIGO " _
                & "Where datevalue([FACTURAS PRV].fecha) >= datevalue(' " & DateText1.Text & "') And datevalue([FACTURAS PRV].fecha) <= datevalue('" & DateText2.Text & "') And [FACTURAS PRV].[IMPORTE-IVA] > 0 " _
                & "ORDER BY [FACTURAS PRV].FECHA"
            Set Snp = DB.OpenRecordset(xSQL)
            If Snp.RecordCount <> 0 Then
                Snp.MoveFirst
                Do Until Snp.EOF
                    Impre.AddNew
                    Impre("0") = titulo
                    Impre("1") = Snp("Razon-Social")
                    Impre("2") = Snp("Fecha")
                    Impre("3") = Snp("Doc") & " " & Snp("Letra") & " " & Format(Snp("Sucursal"), "0000") & "-" & Format(Snp("Nro-Fac"), "00000000")
                    Impre("4") = APunto(Snp("ImpI"), gbSepDec)
                    Impre("5") = DateText1
                    Impre("6") = DateText2
                    Impre("7") = Snp("Nro-Int")
                    Impre.Update
                    Snp.MoveNext
                Loop
            End If
        Else
            xSQL = "SELECT Sum(IIf([FACTURAS PRV]![DOC]='NCP',[FACTURAS PRV]![IMPORTE-IVA]*(-1),[FACTURAS PRV]![IMPORTE-IVA])) AS ImpI " _
                & "FROM [FACTURAS PRV] " _
                & "WHERE datevalue(FECHA) >= datevalue('" & DateText1.Text & "') And datevalue(FECHA) <= datevalue('" & DateText2.Text & "')"
            Set Snp = DB.OpenRecordset(xSQL)
            If Snp.RecordCount <> 0 Then
                Snp.MoveFirst
                Do Until Snp.EOF
                    Impre.AddNew
                    Impre("0") = titulo
                    Impre("4") = APunto(Snp("ImpI"), gbSepDec)
                    Impre("5") = DateText1
                    Impre("6") = DateText2
                    Impre.Update
                    Snp.MoveNext
                Loop
            End If
        
        End If
    End If
    
    If Check1.Value = 0 Then
        Listado "InfIVA", CrystalReport1
    Else
        Listado "InfIVAT", CrystalReport1
    End If
End Sub

Private Sub Limpio()
    BorroFechaL DateText1
    BorroFechaL DateText2
    Check1.Value = 0
    Option1.Value = True
End Sub

Private Sub ValidoDatos()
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

