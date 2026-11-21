VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form rptArtic 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Listado de costos de artículos"
   ClientHeight    =   2625
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5415
   Icon            =   "rptArtic.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2625
   ScaleWidth      =   5415
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox Combo1 
      Height          =   315
      Left            =   600
      Sorted          =   -1  'True
      TabIndex        =   0
      Text            =   "Combo1"
      Top             =   840
      Width           =   4215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&Imprimir"
      Height          =   615
      Left            =   1680
      Picture         =   "rptArtic.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1800
      Width           =   975
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&Cancelar"
      Height          =   615
      Left            =   2760
      Picture         =   "rptArtic.frx":12CC
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1800
      Width           =   975
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   4200
      Top             =   1440
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Tipo de Artículo"
      Height          =   195
      Left            =   600
      TabIndex        =   3
      Top             =   600
      Width           =   1140
   End
End
Attribute VB_Name = "rptArtic"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim tTipos As Recordset
Dim tbImp As Recordset
Dim tbImp2 As Recordset
Dim Qry As QueryDef
Dim Snp As Recordset
Dim Snp2 As Recordset
Private Sub cmdOK_Click_viejo()
    IM.Execute "Delete * from IMPRESION"
    IM.Execute "Delete * from IMPRESION2"
    
    Set tbImp = IM.OpenRecordset("IMPRESION")
    Set tbImp2 = IM.OpenRecordset("IMPRESION2")

    xCons = "Articulos_Costo"
    Set Qry = DB.QueryDefs(xCons)
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveFirst
        Do Until Snp.EOF
            tbImp.AddNew
            tbImp(0) = Snp("Articulos_Tipos.Descripcion")
            tbImp(1) = Snp("Identificacion")
            tbImp(2) = Snp("Materiales.Descripcion")
            tbImp(3) = Snp("Cantidad")
            tbImp(4) = Snp("Pcio_Unit")
            
            Select Case Snp("IdTipo_Articulo")
                Case 1      'Columnas
                    tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                Case 2      'Cenefas
                    If Snp("Formula_Pcio_Cenefas") <> "" Then
                        FormOrig = Snp("Formula_Pcio_Cenefas")
                        FormDest = FormOrig
                        FormDest = Replace(FormDest, "CANTIDAD_PRODUCIDA", 1, 1, -1, vbTextCompare)
                        FormDest = Replace(FormDest, "CANTIDAD", Snp("Cantidad"), 1, -1, vbTextCompare)
                        FormDest = Replace(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"), 1, -1, vbTextCompare)

                        If FormDest <> "" Then
                            tbImp(5) = FormDest
                        Else
                            tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        End If
                    Else
                        tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                Case 3      'Crucetas
                    If Snp("Formula_Pcio_CrucRet") <> "" Then
                        FormOrig = Snp("Formula_Pcio_CrucRet")
                        FormDest = FormOrig
                        FormDest = Replace(FormDest, "CANTIDAD_PRODUCIDA", 1, 1, -1, vbTextCompare)
                        FormDest = Replace(FormDest, "CANTIDAD", Snp("Cantidad"), 1, -1, vbTextCompare)
                        FormDest = Replace(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"), 1, -1, vbTextCompare)

                        If FormDest <> "" Then
                            tbImp(5) = FormDest
                        Else
                            tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        End If
                    
                    Else
                        tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                Case 4      'Ménsulas
                    If Snp("Formula_Pcio_Mensulas") <> "" Then
                        FormOrig = Snp("Formula_Pcio_Mensulas")
                        FormDest = FormOrig
                        FormDest = Replace(FormDest, "CANTIDAD_PRODUCIDA", 1, 1, -1, vbTextCompare)
                        FormDest = Replace(FormDest, "CANTIDAD", Snp("Cantidad"), 1, -1, vbTextCompare)
                        FormDest = Replace(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"), 1, -1, vbTextCompare)

                        If FormDest <> "" Then
                            tbImp(5) = FormDest
                        Else
                            tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        End If
                    
                    Else
                        tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                Case 5      'Módulos
                    tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                Case 6      'Tapas Módulos
                    If Snp("Formula_Pcio_TapaMod") <> "" Then
                        FormOrig = Snp("Formula_Pcio_TapaMod")
                        FormDest = FormOrig

                        FormDest = Replace(FormDest, "CANTIDAD_PRODUCIDA", 1, 1, -1, vbTextCompare)
                        FormDest = Replace(FormDest, "CANTIDAD", Snp("Cantidad"), 1, -1, vbTextCompare)
                        FormDest = Replace(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"), 1, -1, vbTextCompare)

                        If FormDest <> "" Then
                            tbImp(5) = FormDest
                        Else
                            tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        End If
                    Else
                        tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                Case 7      'Vínculos
                    If Snp("Formula_Pcio_Vinculos") <> "" Then
                        FormOrig = Snp("Formula_Pcio_Vinculos")
                        FormDest = FormOrig
                        FormDest = Replace(FormDest, "CANTIDAD_PRODUCIDA", 1, 1, -1, vbTextCompare)
                        FormDest = Replace(FormDest, "CANTIDAD", Snp("Cantidad"), 1, -1, vbTextCompare)
                        FormDest = Replace(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"), 1, -1, vbTextCompare)

                        If FormDest <> "" Then
                            tbImp(5) = FormDest
                        Else
                            tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        End If
                    
                    Else
                        tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                Case 8      'Anclajes
                
                    If Snp("Formula_Pcio_ANCLAJES") <> "" Then
                        FormOrig = Snp("Formula_Pcio_ANCLAJES")
                        FormDest = FormOrig
                    
                        FormDest = Replace(FormDest, "CANTIDAD_PRODUCIDA", 1, 1, -1, vbTextCompare)
                        FormDest = Replace(FormDest, "CANTIDAD", Snp("Cantidad"), 1, -1, vbTextCompare)
                        FormDest = Replace(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"), 1, -1, vbTextCompare)

                        If FormDest <> "" Then
                            tbImp(5) = FormDest
                        Else
                            tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        End If
                    Else
                        tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                
                Case 9      'Bases
                    If Snp("Formula_Pcio_BASES") <> "" Then
                        FormOrig = Snp("Formula_Pcio_BASES")
                        FormDest = FormOrig
                    
                        FormDest = Replace(FormDest, "CANTIDAD_PRODUCIDA", 1, 1, -1, vbTextCompare)
                        FormDest = Replace(FormDest, "CANTIDAD", Snp("Cantidad"), 1, -1, vbTextCompare)
                        FormDest = Replace(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"), 1, -1, vbTextCompare)

                        If FormDest <> "" Then
                            tbImp(5) = FormDest
                        Else
                            tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        End If
                    Else
                        tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                
                
                Case 10     'Barrales
                    tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                Case 11     'Dados
                    If Snp("Formula_Pcio_Dados") <> "" Then
                        FormOrig = Snp("Formula_Pcio_Dados")
                        FormDest = FormOrig
                    
                        FormDest = Replace(FormDest, "CANTIDAD_PRODUCIDA", 1, 1, -1, vbTextCompare)
                        FormDest = Replace(FormDest, "CANTIDAD", Snp("Cantidad"), 1, -1, vbTextCompare)
                        FormDest = Replace(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"), 1, -1, vbTextCompare)

                        If FormDest <> "" Then
                            tbImp(5) = FormDest
                        Else
                            tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        End If
                    Else
                        tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                Case 12     'Lajas
                
                    If Snp("Formula_Pcio_LAJAS") <> "" Then
                        FormOrig = Snp("Formula_Pcio_lAJAS")
                        FormDest = FormOrig
                    
                        FormDest = Replace(FormDest, "CANTIDAD_PRODUCIDA", 1, 1, -1, vbTextCompare)
                        FormDest = Replace(FormDest, "CANTIDAD", Snp("Cantidad"), 1, -1, vbTextCompare)
                        FormDest = Replace(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"), 1, -1, vbTextCompare)

                        If FormDest <> "" Then
                            tbImp(5) = FormDest
                        Else
                            tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        End If
                    Else
                        tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                
                Case 13     'Mojones
                
                    If Snp("Formula_Pcio_MOJONES") <> "" Then
                        FormOrig = Snp("Formula_Pcio_MOJONES")
                        FormDest = FormOrig
                    
                        FormDest = Replace(FormDest, "CANTIDAD_PRODUCIDA", 1, 1, -1, vbTextCompare)
                        FormDest = Replace(FormDest, "CANTIDAD", Snp("Cantidad"), 1, -1, vbTextCompare)
                        FormDest = Replace(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"), 1, -1, vbTextCompare)

                        If FormDest <> "" Then
                            tbImp(5) = FormDest
                        Else
                            tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        End If
                    Else
                        tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                
                Case 14     'Postes
                    If Snp("Formula_Pcio_POSTES") <> "" Then
                        FormOrig = Snp("Formula_Pcio_POSTES")
                        FormDest = FormOrig
                    
                        FormDest = Replace(FormDest, "CANTIDAD_PRODUCIDA", 1, 1, -1, vbTextCompare)
                        FormDest = Replace(FormDest, "CANTIDAD", Snp("Cantidad"), 1, -1, vbTextCompare)
                        FormDest = Replace(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"), 1, -1, vbTextCompare)

                        If FormDest <> "" Then
                            tbImp(5) = FormDest
                        Else
                            tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        End If
                    Else
                        tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                
                
                Case 15     'Pilares
                    If Snp("Formula_Pcio_PILARES") <> "" Then
                        FormOrig = Snp("Formula_Pcio_PILARES")
                        FormDest = FormOrig
                    
                        FormDest = Replace(FormDest, "CANTIDAD_PRODUCIDA", 1, 1, -1, vbTextCompare)
                        FormDest = Replace(FormDest, "CANTIDAD", Snp("Cantidad"), 1, -1, vbTextCompare)
                        FormDest = Replace(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"), 1, -1, vbTextCompare)

                        If FormDest <> "" Then
                            tbImp(5) = FormDest
                        Else
                            tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        End If
                    Else
                        tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                
                
                Case 16     'Perfiles
                Case 17     'Plataformas
                    If Snp("Formula_Pcio_Plataf") <> "" Then
                        FormOrig = Snp("Formula_Pcio_Plataf")
                        FormDest = FormOrig
                    
                        FormDest = Replace(FormDest, "CANTIDAD_PRODUCIDA", 1, 1, -1, vbTextCompare)
                        FormDest = Replace(FormDest, "CANTIDAD", Snp("Cantidad"), 1, -1, vbTextCompare)
                        FormDest = Replace(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"), 1, -1, vbTextCompare)

                        If FormDest <> "" Then
                            tbImp(5) = FormDest
                        Else
                            tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        End If
                    Else
                        tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                Case 18     'Vigas
                    If Snp("Formula_Pcio_VIGAS") <> "" Then
                        FormOrig = Snp("Formula_Pcio_VIGAS")
                        FormDest = FormOrig
                    
                        FormDest = Replace(FormDest, "CANTIDAD_PRODUCIDA", 1, 1, -1, vbTextCompare)
                        FormDest = Replace(FormDest, "CANTIDAD", Snp("Cantidad"), 1, -1, vbTextCompare)
                        FormDest = Replace(FormDest, "PCIO_UNITARIO", Snp("Pcio_Unit"), 1, -1, vbTextCompare)

                        If FormDest <> "" Then
                            tbImp(5) = FormDest
                        Else
                            tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                        End If
                    Else
                        tbImp(5) = Snp("Cantidad") & " * " & Snp("Pcio_Unit")
                    End If
                
            End Select
            
            tbImp(5) = APunto(tbImp(5))
            Fd = tbImp(5)
            
            On Error Resume Next
            If Not IsNull(Fd) Then
                Set R = DB.OpenRecordset("Select " & Fd & " as Rdo from Materiales")
                If R.RecordCount > 0 Then
                    R.MoveFirst
                    tbImp(9) = Round(R("Rdo"), 3)
                Else
                    tbImp(9) = 0
                End If
            Else
                tbImp(9) = 0
            End If
            Set R = Nothing
                        
            tbImp(6) = Snp("GGrales_xUni_Porc_Base")
            tbImp(7) = Snp("Impuestos_Porc_Base")
            tbImp(8) = Snp("Amort_xUni_Base")
            tbImp.Update

            Snp.MoveNext
        Loop
    End If
    
    
    strSQL = "SELECT Impresion.[0] AS Tipo, Impresion.[1] AS Articulo, " _
            & "SUM([Impresion]![9]) AS Pcio_Total, " _
            & "FIRST(Impresion.[6]) AS PorcGG, FIRST(Impresion.[7]) AS PorcImp, " _
            & "([PorcGG]*[Pcio_Total]/100) AS GGrales, ([PorcImp]*[Pcio_Total]/100) AS Impuestos, " _
            & "FIRST(Impresion.[8]) AS Amort, [Pcio_Total]+[GGrales]+[Impuestos]+[Amort] AS Tot " _
            & "FROM Impresion " _
            & "GROUP BY Impresion.[0], Impresion.[1]"
    
    
    On Error GoTo 0
    Set Snp2 = IM.OpenRecordset(strSQL)
    
    If Snp2.RecordCount > 0 Then
        Snp2.MoveLast: Snp2.MoveFirst
        Do Until Snp2.EOF
            tbImp2.AddNew
            tbImp2(0) = Snp2("Tipo")
            tbImp2(1) = Snp2("Articulo")
            tbImp2(2) = Snp2("Pcio_Total")
            tbImp2(3) = Snp2("GGrales")
            tbImp2(4) = Snp2("Impuestos")
            tbImp2(5) = Snp2("Amort")
            tbImp2(6) = Snp2("Tot")
            tbImp2.Update
            Snp2.MoveNext
        Loop
    End If
    
    'pongo una pausa
    MsgBox "Generando reporte...", vbOKOnly
    
    
    Listado "\Costos\rptArtic", CrystalReport1
End Sub

Private Sub cmdOK_Click()
    IM.Execute "Delete * from IMPRESION"
    
    Set tbImp = IM.OpenRecordset("IMPRESION")

    xCons = "Rpt_Articulos_Costo"
    Set Qry = DB.QueryDefs(xCons)
    Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
    If Snp.RecordCount > 0 Then
        Snp.MoveFirst
        Do Until Snp.EOF
            tbImp.AddNew
            tbImp(0) = Snp("Articulos_Tipos.Descripcion")
            tbImp(1) = Snp("Identificacion")
            tbImp(2) = Snp("Articulos.Descripcion")
            tbImp(3) = Snp("Valor_Final_Base")
            tbImp.Update

            Snp.MoveNext
        Loop
    End If
    
    Listado "\Costos\rptArtic", CrystalReport1
End Sub


Private Sub Combo1_GotFocus()
    Foco Combo1
End Sub


Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo1.Text = "" Then
            Combo1.Text = "(Todos)"
            Combo1.Tag = "*"
        Else
            BCombo Me, Combo1, "Articulos_Tipos", "DESCRIPCION", "IDTIPO_ARTICULO", 2, "", tTipos
        End If
        If Combo1.Tag <> "" Then cmdOK.SetFocus
    End If
End Sub


Private Sub Form_Load()
    Set tTipos = DB.OpenRecordset("Articulos_Tipos")
   
    Lleno tTipos, Combo1, "Descripcion"
    Combo1.Text = ""
    Combo1.Tag = ""
'    Permiso = qPermisos(ByVal gbNivel, "CST??")
End Sub


