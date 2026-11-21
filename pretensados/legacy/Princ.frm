VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "Comdlg32.ocx"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "comctl32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form Principio 
   Appearance      =   0  'Flat
   BackColor       =   &H00000040&
   Caption         =   "Pretensados BALCARCE"
   ClientHeight    =   9630
   ClientLeft      =   405
   ClientTop       =   2085
   ClientWidth     =   15240
   FillStyle       =   6  'Cross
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
   Icon            =   "Princ.frx":0000
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   9630
   ScaleWidth      =   15240
   StartUpPosition =   2  'CenterScreen
   Begin ComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   420
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   15240
      _ExtentX        =   26882
      _ExtentY        =   741
      Appearance      =   1
      _Version        =   327682
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   720
      Top             =   840
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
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
   Begin ComctlLib.ImageList ImageList1 
      Left            =   5520
      Top             =   3360
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   327682
   End
   Begin VB.Image Image2 
      Height          =   750
      Left            =   240
      Picture         =   "Princ.frx":058A
      Top             =   8760
      Width           =   780
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   255
      Left            =   1080
      TabIndex        =   0
      Top             =   9000
      Width           =   3975
   End
   Begin VB.Image Image1 
      Height          =   13500
      Left            =   -120
      Picture         =   "Princ.frx":0D7E
      Top             =   360
      Width           =   21600
   End
   Begin VB.Menu GesM 
      Caption         =   "Pedidos"
      Index           =   1
      Begin VB.Menu OCM 
         Caption         =   "Ordenes de Compra"
      End
      Begin VB.Menu RemM 
         Caption         =   "Remitos"
      End
      Begin VB.Menu rnf 
         Caption         =   "Remitos - Cambio de estado"
      End
      Begin VB.Menu dev 
         Caption         =   "Devoluciones"
      End
      Begin VB.Menu s4 
         Caption         =   "-"
      End
      Begin VB.Menu consm 
         Caption         =   "Consultas"
         Begin VB.Menu COCM 
            Caption         =   "Ordenes de Compra"
         End
         Begin VB.Menu ConAPE 
            Caption         =   "Artículos Pdtes. de Entrega"
         End
         Begin VB.Menu ConRem 
            Caption         =   "Remitos"
         End
         Begin VB.Menu Rnof 
            Caption         =   "Remitos no facturados"
         End
      End
      Begin VB.Menu IPe 
         Caption         =   "Informes"
         Begin VB.Menu ArtPInf 
            Caption         =   "Entregas Pendientes"
         End
         Begin VB.Menu epm 
            Caption         =   "Entregas Pdtes. por fecha"
         End
         Begin VB.Menu ae 
            Caption         =   "Entregas realizadas"
         End
         Begin VB.Menu ccam 
            Caption         =   "Carga de camiones"
         End
         Begin VB.Menu t 
            Caption         =   "-"
         End
         Begin VB.Menu mc 
            Caption         =   "Mejor Cliente"
         End
         Begin VB.Menu mcxa 
            Caption         =   "Mejor Clte. por Artículo"
         End
      End
      Begin VB.Menu s1 
         Caption         =   "-"
      End
      Begin VB.Menu Salir 
         Caption         =   "Salir"
         Shortcut        =   ^S
      End
   End
   Begin VB.Menu mnuO 
      Caption         =   "Obras"
      Begin VB.Menu mOO 
         Caption         =   "Inicio de Obras"
      End
      Begin VB.Menu mOOf 
         Caption         =   "Finalización de Obras"
      End
      Begin VB.Menu ss 
         Caption         =   "-"
      End
      Begin VB.Menu rO 
         Caption         =   "Remitos por Obra"
      End
      Begin VB.Menu jiji 
         Caption         =   "-"
      End
      Begin VB.Menu mOc 
         Caption         =   "Costo mano de obra"
      End
      Begin VB.Menu momo 
         Caption         =   "Carga de mano de obra"
      End
      Begin VB.Menu kk 
         Caption         =   "-"
      End
      Begin VB.Menu moi 
         Caption         =   "Informes"
         Begin VB.Menu moco 
            Caption         =   "Costo de Obras"
         End
         Begin VB.Menu moimo 
            Caption         =   "Mano de obra en Obras fuera de producción"
         End
         Begin VB.Menu moimeo 
            Caption         =   "Materiales entregados en Obras"
         End
      End
   End
   Begin VB.Menu FactM 
      Caption         =   "Facturación"
      Begin VB.Menu CliM 
         Caption         =   "Clientes"
      End
      Begin VB.Menu cec 
         Caption         =   "Cambio estado Clientes"
      End
      Begin VB.Menu lc 
         Caption         =   "Listado de Clientes"
      End
      Begin VB.Menu fdh 
         Caption         =   "-"
      End
      Begin VB.Menu FAM 
         Caption         =   "Facturas"
      End
      Begin VB.Menu fer 
         Caption         =   "Facturas - Edición del nro. de remito"
      End
      Begin VB.Menu NDM 
         Caption         =   "Notas de Débito"
      End
      Begin VB.Menu NCM 
         Caption         =   "Notas de Crédito"
      End
      Begin VB.Menu U 
         Caption         =   "-"
      End
      Begin VB.Menu ImpFa 
         Caption         =   "Impresión de Documentos"
      End
      Begin VB.Menu anud 
         Caption         =   "Anulación de Documentos impresos"
      End
      Begin VB.Menu elid 
         Caption         =   "Eliminación de Documentos no impresos"
      End
      Begin VB.Menu sdf 
         Caption         =   "-"
      End
      Begin VB.Menu CobM 
         Caption         =   "Cobranzas"
      End
      Begin VB.Menu DepM 
         Caption         =   "Depósitos"
      End
      Begin VB.Menu MovCC 
         Caption         =   "Movimientos de Cuentas"
      End
      Begin VB.Menu aj 
         Caption         =   "Ajustes de Cta. Cte."
      End
      Begin VB.Menu cancd 
         Caption         =   "Cancelación de Documentos"
      End
      Begin VB.Menu gd 
         Caption         =   "-"
      End
      Begin VB.Menu ConFa 
         Caption         =   "Consultas"
         Begin VB.Menu FEM 
            Caption         =   "Facturas emitidas"
         End
      End
      Begin VB.Menu Inffa 
         Caption         =   "Informes"
         Begin VB.Menu Inff 
            Caption         =   "Facturación"
         End
         Begin VB.Menu InfC 
            Caption         =   "Cobranza"
         End
         Begin VB.Menu fyc 
            Caption         =   "Facturación y Cobranza"
         End
         Begin VB.Menu icm 
            Caption         =   "Cobranzas del Mes"
         End
         Begin VB.Menu ccc 
            Caption         =   "Cta. Cte. Clientes"
         End
         Begin VB.Menu SNet 
            Caption         =   "Saldos Netos"
         End
         Begin VB.Menu FacP 
            Caption         =   "Facturas pdtes. de cobro"
         End
         Begin VB.Menu s5 
            Caption         =   "-"
         End
         Begin VB.Menu chqc 
            Caption         =   "Cheques en cartera"
         End
         Begin VB.Menu LB 
            Caption         =   "Libro Banco"
         End
         Begin VB.Menu Resb 
            Caption         =   "Resumen Bancario"
         End
         Begin VB.Menu ifvl 
            Caption         =   "Informe Valores"
         End
         Begin VB.Menu iiva 
            Caption         =   "Informe de IVA"
         End
         Begin VB.Menu expiv 
            Caption         =   "Exportar Libro IVA Ventas"
         End
         Begin VB.Menu q 
            Caption         =   "-"
         End
         Begin VB.Menu vt 
            Caption         =   "Ventas a terceros"
         End
         Begin VB.Menu mci 
            Caption         =   "Consumo Interno"
         End
         Begin VB.Menu grafv 
            Caption         =   "Gráfico de ventas"
         End
         Begin VB.Menu cvm 
            Caption         =   "Costo de Ventas del mes"
         End
         Begin VB.Menu w 
            Caption         =   "-"
         End
         Begin VB.Menu rmes 
            Caption         =   "Resumen Mensual (por Rem.)"
         End
         Begin VB.Menu rmf 
            Caption         =   "Resumen Mensual (por Fac.)"
         End
         Begin VB.Menu y 
            Caption         =   "-"
         End
         Begin VB.Menu pc 
            Caption         =   "Percepciones"
         End
         Begin VB.Menu rc 
            Caption         =   "Retenciones"
         End
      End
   End
   Begin VB.Menu PrvM 
      Caption         =   "Proveedores"
      Begin VB.Menu ProvM 
         Caption         =   "Proveedores"
      End
      Begin VB.Menu ñl 
         Caption         =   "-"
      End
      Begin VB.Menu Fp 
         Caption         =   "Facturas"
      End
      Begin VB.Menu NDPr 
         Caption         =   "Notas de Débito"
      End
      Begin VB.Menu NCPr 
         Caption         =   "Notas de Crédito"
      End
      Begin VB.Menu it 
         Caption         =   "-"
      End
      Begin VB.Menu op 
         Caption         =   "Ordenes de Pago"
      End
      Begin VB.Menu pv 
         Caption         =   "Pagos varios"
      End
      Begin VB.Menu opd 
         Caption         =   "Ordenes de Pago directas"
      End
      Begin VB.Menu ppv 
         Caption         =   "-"
      End
      Begin VB.Menu accp 
         Caption         =   "Ajustes de Cta. Cte."
      End
      Begin VB.Menu cdp 
         Caption         =   "Cancelación de Documentos"
      End
      Begin VB.Menu hj 
         Caption         =   "-"
      End
      Begin VB.Menu coansd 
         Caption         =   "Consultas"
         Begin VB.Menu fr 
            Caption         =   "Facturas recibidas"
         End
      End
      Begin VB.Menu InforM 
         Caption         =   "Informes"
         Begin VB.Menu fasdklg 
            Caption         =   "Facturas"
         End
         Begin VB.Menu pagi 
            Caption         =   "Deudas y Pagos"
         End
         Begin VB.Menu ccp 
            Caption         =   "Cta. Cte. Proveedores"
         End
         Begin VB.Menu fpp 
            Caption         =   "Facturas Pdtes. de pago"
         End
         Begin VB.Menu sp 
            Caption         =   "Saldos de Proveedores"
         End
         Begin VB.Menu uy 
            Caption         =   "-"
         End
         Begin VB.Menu ceef 
            Caption         =   "Cheques por fecha de emisión"
         End
         Begin VB.Menu cefv 
            Caption         =   "Cheques por fecha de vencimiento"
         End
         Begin VB.Menu sep10 
            Caption         =   "-"
         End
         Begin VB.Menu imop 
            Caption         =   "Impresión de OP"
         End
         Begin VB.Menu iopd 
            Caption         =   "Impresión de OP Directa"
         End
         Begin VB.Menu iop 
            Caption         =   "Ordenes de Pago"
         End
         Begin VB.Menu opm 
            Caption         =   "Ordenes de Pago del mes"
         End
         Begin VB.Menu yy 
            Caption         =   "-"
         End
         Begin VB.Menu pcm 
            Caption         =   "Pagos y Cobranzas del mes"
         End
         Begin VB.Menu qzq 
            Caption         =   "-"
         End
         Begin VB.Menu mjp 
            Caption         =   "Mejor Proveedor"
         End
         Begin VB.Menu z 
            Caption         =   "-"
         End
         Begin VB.Menu pp 
            Caption         =   "Percepciones"
         End
         Begin VB.Menu rp 
            Caption         =   "Retenciones"
         End
      End
   End
   Begin VB.Menu Pro 
      Caption         =   "Producción"
      Begin VB.Menu TipM 
         Caption         =   "Tipos de Artículos"
      End
      Begin VB.Menu ArtM 
         Caption         =   "Artículos"
      End
      Begin VB.Menu Cos 
         Caption         =   "Costos"
      End
      Begin VB.Menu opi 
         Caption         =   "-"
      End
      Begin VB.Menu StoM 
         Caption         =   "Ajustes de Stock"
      End
      Begin VB.Menu MovS 
         Caption         =   "Movimientos de Stock"
      End
      Begin VB.Menu prd 
         Caption         =   "Producción diaria"
      End
      Begin VB.Menu oeeo 
         Caption         =   "-"
      End
      Begin VB.Menu ip 
         Caption         =   "Informes"
         Begin VB.Menu lart 
            Caption         =   "Lista de Artículos"
         End
         Begin VB.Menu s48 
            Caption         =   "-"
         End
         Begin VB.Menu pM 
            Caption         =   "Producción Mensual"
         End
         Begin VB.Menu cpm 
            Caption         =   "Costo de Producción Mensual"
         End
         Begin VB.Menu recg 
            Caption         =   "Recupero de Gastos"
         End
         Begin VB.Menu eee 
            Caption         =   "-"
         End
         Begin VB.Menu shis 
            Caption         =   "Stock Histórico"
         End
         Begin VB.Menu CStk 
            Caption         =   "Control de stock"
         End
         Begin VB.Menu mstk 
            Caption         =   "Movimientos de Stock"
         End
         Begin VB.Menu ipv 
            Caption         =   "Precios de venta"
         End
      End
   End
   Begin VB.Menu MatM 
      Caption         =   "Materiales"
      Begin VB.Menu tmm 
         Caption         =   "Tipos de Materiales"
      End
      Begin VB.Menu mm 
         Caption         =   "Materias Primas"
      End
      Begin VB.Menu rtur 
         Caption         =   "-"
      End
      Begin VB.Menu smm 
         Caption         =   "Ajustes de Stock"
      End
      Begin VB.Menu ingm 
         Caption         =   "Ingreso de Materiales"
      End
      Begin VB.Menu cdim 
         Caption         =   "Consumo diario"
      End
      Begin VB.Menu cmpef 
         Caption         =   "Consumo entre fechas"
      End
      Begin VB.Menu wer 
         Caption         =   "-"
      End
      Begin VB.Menu IMP 
         Caption         =   "Informes"
         Begin VB.Menu immp 
            Caption         =   "Movimiento de Materiales"
         End
         Begin VB.Menu ishmp 
            Caption         =   "Stock Histórico"
         End
      End
   End
   Begin VB.Menu PersM 
      Caption         =   "Personal"
      Begin VB.Menu Emp 
         Caption         =   "Personal"
      End
      Begin VB.Menu CAsi 
         Caption         =   "Control de Asistencia"
      End
      Begin VB.Menu ja 
         Caption         =   "-"
      End
      Begin VB.Menu IPer 
         Caption         =   "Informes"
         Begin VB.Menu AM 
            Caption         =   "Asistencia Mensual"
         End
         Begin VB.Menu ap 
            Caption         =   "Asistencia por empleado"
         End
         Begin VB.Menu aet 
            Caption         =   "Asistencia por empleado (totalizado)"
         End
         Begin VB.Menu shfhd 
            Caption         =   "-"
         End
         Begin VB.Menu LisP 
            Caption         =   "Listado de Personal"
         End
         Begin VB.Menu tal 
            Caption         =   "Talles"
         End
      End
   End
   Begin VB.Menu TabM 
      Caption         =   "Tablas"
      Begin VB.Menu SucM 
         Caption         =   "Sucursales"
      End
      Begin VB.Menu sadf 
         Caption         =   "-"
      End
      Begin VB.Menu BanM 
         Caption         =   "Cuentas Bancarias"
      End
      Begin VB.Menu CarM 
         Caption         =   "Carteras"
      End
      Begin VB.Menu Sdob 
         Caption         =   "Saldos Carteras"
      End
      Begin VB.Menu CuM 
         Caption         =   "Cuentas Contables"
      End
      Begin VB.Menu FPagM 
         Caption         =   "Formas de Pago"
      End
      Begin VB.Menu IvaM 
         Caption         =   "IVA"
      End
      Begin VB.Menu s3 
         Caption         =   "-"
      End
      Begin VB.Menu OS 
         Caption         =   "Obras Sociales"
      End
      Begin VB.Menu afs 
         Caption         =   "AFJP"
      End
      Begin VB.Menu s2 
         Caption         =   "-"
      End
      Begin VB.Menu tpt 
         Caption         =   "Transportistas"
      End
      Begin VB.Menu CiudT 
         Caption         =   "Ciudades"
      End
      Begin VB.Menu ProvT 
         Caption         =   "Provincias"
      End
      Begin VB.Menu ecv 
         Caption         =   "Estado Civil"
      End
      Begin VB.Menu tt 
         Caption         =   "Turnos"
      End
      Begin VB.Menu sss 
         Caption         =   "-"
      End
      Begin VB.Menu isob 
         Caption         =   "Sobres Clientes"
      End
      Begin VB.Menu SobP 
         Caption         =   "Sobres Proveedores"
      End
   End
   Begin VB.Menu SegM 
      Caption         =   "Seguridad"
      Visible         =   0   'False
      Begin VB.Menu mUs 
         Caption         =   "Usuarios"
      End
      Begin VB.Menu sNiv 
         Caption         =   "Niveles"
      End
      Begin VB.Menu sfs 
         Caption         =   "-"
      End
      Begin VB.Menu mPer 
         Caption         =   "Permisos"
         Begin VB.Menu pPed 
            Caption         =   "Pedidos"
         End
         Begin VB.Menu pFac 
            Caption         =   "Facturación"
         End
         Begin VB.Menu pPrv 
            Caption         =   "Proveedores"
         End
         Begin VB.Menu pPrd 
            Caption         =   "Producción"
         End
         Begin VB.Menu pMat 
            Caption         =   "Materiales"
         End
         Begin VB.Menu pPrs 
            Caption         =   "Personal"
         End
         Begin VB.Menu pTab 
            Caption         =   "Tablas"
         End
         Begin VB.Menu pSeg 
            Caption         =   "Seguridad"
         End
      End
   End
   Begin VB.Menu titulo 
      Caption         =   "Ayuda"
      Begin VB.Menu Conte 
         Caption         =   "Contenido"
         Shortcut        =   {F1}
      End
      Begin VB.Menu ji 
         Caption         =   "-"
      End
      Begin VB.Menu Acerca 
         Caption         =   "Acerca de..."
      End
   End
End
Attribute VB_Name = "Principio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Lista As Recordset



Private Sub accp_Click()
    AjustesP.Show 1
End Sub


Private Sub Acerca_Click()
    AcercaDe.Show 1
End Sub

Private Sub ae_Click()
    InfEnt.Show 1
End Sub

Private Sub aet_Click()
    InfAsistT.Show 1
End Sub

Private Sub afs_Click()
    AFJP.Show 1
End Sub

Private Sub aj_Click()
    Ajustes.Show 1
End Sub

Private Sub AM_Click()
    InfAMes.Show 1
End Sub

Private Sub anud_Click()
    AnulDoc.Show 1
End Sub

Private Sub ap_Click()
    InfAsist.Show 1
End Sub

Private Sub ArtM_Click()
    Articulos.Show 1
End Sub

Private Sub ArtPInf_Click()
    InfArtP.Show 1
End Sub

Private Sub BanM_Click()
    Bancos.Show 1
End Sub

Private Sub cancd_Click()
    CancDoc.Show 1
End Sub

Private Sub CarM_Click()
    Carteras.Show 1
End Sub


Private Sub CAsi_Click()
    CAsist.Show 1
End Sub

Private Sub ccam_Click()
    InfCargas.Show 1
End Sub

Private Sub ccc_Click()
    InforCC.Show 1
End Sub

Private Sub ccp_Click()
    InfCCP.Show 1
End Sub

Private Sub cdim_Click()
    ConsumoMP.Show 1
End Sub

Private Sub cdp_Click()
    CancDocP.Show 1
End Sub


Private Sub cec_Click()
    StCltes.Show 1
End Sub

Private Sub ceef_Click()
    InfChqP.Show 1
End Sub

Private Sub cefv_Click()
    InfChqFV.Show 1
End Sub


Private Sub chqc_Click()
    InfChq.Show 1
End Sub

Private Sub CiudT_Click()
    Ciudades.Show 1
End Sub

Private Sub CliM_Click()
    Clientes.Show 1
End Sub

Private Sub cmpef_Click()
    ConsumoMPPer.Show 1
End Sub

Private Sub CobM_Click()
    Cobranzas.Show 1
End Sub

Private Sub COCM_Click()
    BusqOC.Show 1
End Sub

Private Sub ConAPE_Click()
    OCPdtes.Text1 = "(Todos)"
    OCPdtes.Text1.Tag = "*"
    OCPdtes.Command3.Enabled = False
    OCPdtes.Show 1
End Sub

Private Sub ConRem_Click()
    BusqRem.Show 1
End Sub

Private Sub conte_Click()
    MsgBox "Aún no implementado", vbCritical
    
'    CommonDialog1.HelpCommand = cdlHelpContents
'    CommonDialog1.ShowHelp
End Sub

Private Sub Cos_Click()
    LCostos.Show 1
End Sub

Private Sub cpm_Click()
    InfCosPM.Show 1
End Sub

Private Sub CStk_Click()
    CStock.Show 1
End Sub

Private Sub CuM_Click()
    CtasCont.Show 1
End Sub

Private Sub cvm_Click()
    InfCosVM.Show 1
End Sub

Private Sub DepM_Click()
    Depositos.Show 1
End Sub


Private Sub dev_Click()
    Devolucion.Show 1
End Sub

Private Sub ecv_Click()
    EstCivil.Show 1
End Sub

Private Sub elid_Click()
    BorrDoc.Show 1
End Sub

Private Sub Emp_Click()
    Empleados.Show 1
End Sub

Private Sub epm_Click()
    InfEntM.Show 1
End Sub

Private Sub expiv_Click()
    ExportIV.Show 1
End Sub

Private Sub FacP_Click()
    InFacPC.Show 1
End Sub

Private Sub FAM_Click()
    Facturas.Show 1
End Sub

Private Sub fasdklg_Click()
    InFacP.Show 1
End Sub

Private Sub FEM_Click()
    BusqFac.Show 1
End Sub

Private Sub fer_Click()
    FactRem.Show 1
End Sub

Private Sub Form_Load()
    Move 0, 0, Screen.Width, Screen.Height
    '------------------------------------------------------------
    'Saco el path y le agrego "\" si no la tiene
    AppPath = App.Path
    AppPath = IIf(Right(AppPath, 1) = "\", AppPath, AppPath & "\")
    L = Len(AppPath)
    
    'Obtengo path de datos y de reportes
'    DataPath = AppPath & "DATA\"
'    RptPath = AppPath & "SOURCE\"
    DataPath = AppPath
    RptPath = AppPath
    Set DB = OpenDatabase(DataPath & "PretBalcarce.MDB")
    Set SG = OpenDatabase(DataPath & "\SEGURIDAD\SEGURIDAD.MDB")
    Set IM = OpenDatabase("C:\Temp\Impresion.MDB")
    App.HelpFile = DataPath & "FABRICA.HLP"
    CommonDialog1.HelpFile = DataPath & "FABRICA.HLP"
    
    'Lista de Costos activa
    Set Lista = DB.OpenRecordset("COSTOS")
    Lista.Index = "Activa"
    Lista.Seek "=", "S"
    If Lista.NoMatch Then
        MsgBox "¡No hay lista de costos Activa!", vbExclamation
        gListaC = 0
    Else
        gListaC = Lista("Codigo")
    End If
    
    xNro = Format(123.45, "Fixed")
    gbSepDec = Mid(xNro, 4, 1)
End Sub



Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Set qAct = SG.QueryDefs("Desactivar_Usuario")
    qAct!Cod = gbUser
    qAct.Execute
    DB.Close
    IM.Close
    SG.Close
    End
End Sub


Private Sub Fp_Click()
    FactPrv.Show 1
End Sub

Private Sub FPagM_Click()
    ForPago.Show 1
End Sub

Private Sub fpp_Click()
    InFacPP.Show 1
End Sub

Private Sub fr_Click()
    BusqFacP.Show 1
End Sub

Private Sub fyc_Click()
    InFaCob.Show 1
End Sub

Private Sub grafv_Click()
    GrafVtas.Show 1
End Sub

Private Sub icm_Click()
    InfCoMes.Show 1
End Sub


Private Sub ifvl_Click()
    InfVal.Show 1
End Sub

Private Sub iiva_Click()
    InfIVA.Show 1
End Sub



Private Sub immp_Click()
    InfMovMP.Show 1
End Sub

Private Sub imop_Click()
    ImpYaOP.Show 1
End Sub

Private Sub ImpFa_Click()
'    EmiFac.Show 1
    Impresor.Show 1
End Sub

Private Sub InfC_Click()
    InfCob.Show 1
End Sub

Private Sub InfF_Click()
    InfFact.Show 1
End Sub

Private Sub ingm_Click()
    RemProv.Show 1
End Sub

Private Sub iop_Click()
    InfOP.Show 1
End Sub

Private Sub iopd_Click()
    ImpYaOPD.Show 1
End Sub

Private Sub ipv_Click()
    PciosVta.Show 1
End Sub

Private Sub ishmp_Click()
    InfSHisMP.Show 1
End Sub

Private Sub isob_Click()
    Sobres.Show 1
End Sub

Private Sub IvaM_Click()
    Iva.Show 1
End Sub

Private Sub lart_Click()
    Permiso = qPermisos(ByVal gbNivel, "PRO06")
    If InStr(Permiso, "I") = 0 Then
        MsgBox "No tiene autorización para Imprimir", vbCritical
        Exit Sub
    End If
    Listado "ListArt", CrystalReport1
End Sub

Private Sub LB_Click()
    LibroBco.Show 1
End Sub

Private Sub lc_Click()
    InfCltes.Show 1
End Sub

Private Sub LisP_Click()
    InfPers.Show 1
End Sub

Private Sub MC_Click()
    InfMejor.Show 1
End Sub

Private Sub mci_Click()
    InfConsI.Show 1
End Sub

Private Sub mcxa_Click()
    InfMejxA.Show 1
End Sub


Private Sub mjp_Click()
    MejorPrv.Show 1
End Sub

Private Sub mm_Click()
    MatPrima.Show 1
End Sub

Private Sub mOc_Click()
    ObrasCostoMO.Show 1
End Sub

Private Sub moco_Click()
    InfCosObra.Show 1
End Sub

Private Sub moimeo_Click()
    InfMatOb.Show 1
End Sub

Private Sub moimo_Click()
    InfMObras.Show 1
End Sub


Private Sub mOMO_Click()
    ObrasMO.Show 1
End Sub

Private Sub mOO_Click()
    Obras.Show 1
End Sub

Private Sub mOOf_Click()
    ObrasFin.Show 1
End Sub

Private Sub MovCC_Click()
    MovCCBco.Show 1
End Sub

Private Sub MovS_Click()
    MovStock.Show 1
End Sub

Private Sub mstk_Click()
    InfStock.Show 1
End Sub

Private Sub mUs_Click()
    'Usuarios.Show 1
End Sub

Private Sub NCM_Click()
    NC.Show 1
End Sub

Private Sub NCPr_Click()
    NCP.Show 1
End Sub

Private Sub NDM_Click()
    ND.Show 1
End Sub

Private Sub NDPr_Click()
    NDP.Show 1
End Sub

Private Sub OCM_Click()
    OrdenC.Show 1
End Sub

Private Sub op_Click()
    Pagos.Show 1
End Sub

Private Sub opd_Click()
    OPDirecta.Show 1
End Sub

Private Sub opm_Click()
    InfOPMes.Show 1
End Sub

Private Sub OS_Click()
    OSocial.Show 1
End Sub

Private Sub pagi_Click()
    InfPago.Show 1
End Sub

Private Sub pc_Click()
    InfPercC.Show 1
End Sub

Private Sub pcm_Click()
    InfPyC.Show 1
End Sub

Private Sub pm_Click()
    InfPMes.Show 1
End Sub

Private Sub pp_Click()
    InfPercP.Show 1
End Sub

Private Sub prd_Click()
    ProDiaria.Show 1
End Sub

Private Sub ProvM_Click()
    Proveedores.Show 1
End Sub

Private Sub ProvT_Click()
    Provincias.Show 1
End Sub

Private Sub pTab_Click()
'    PerTab.Show 1
End Sub

Private Sub pv_Click()
'    MsgBox "Aún no implementado", vbCritical
    PagosVs.Show 1
End Sub

Private Sub rc_Click()
    InfRetC.Show 1
End Sub

Private Sub recg_Click()
    InfRecGt.Show 1
End Sub

Private Sub RemM_Click()
    Remitos.Show 1
End Sub

Private Sub Resb_Click()
    ResBco.Show 1
End Sub

Private Sub rmes_Click()
    ResMes.Show 1
End Sub

Private Sub rmf_Click()
    ResMesFA.Show 1
End Sub

Private Sub rnf_Click()
    RemEdit.Show 1
End Sub

Private Sub Rnof_Click()
    RemPdtes.Text1 = "(Todos)"
    RemPdtes.Text1.Tag = "*"
    RemPdtes.Command3.Enabled = False
    RemPdtes.Show 1
End Sub

Private Sub rO_Click()
    RemObra.Show 1
End Sub

Private Sub rp_Click()
    InfRetP.Show 1
End Sub

Private Sub Salir_Click()
    End
End Sub


Private Sub Sdob_Click()
    SdosBco.Show 1
End Sub

Private Sub shis_Click()
    InfSHis.Show 1
End Sub

Private Sub smm_Click()
    StockMP.Show 1
End Sub

Private Sub SNet_Click()
    SNetos.Show 1
End Sub

Private Sub sNiv_Click()
    Niveles.Show 1
End Sub

Private Sub SobP_Click()
    SobresP.Show 1
End Sub

Private Sub sp_Click()
    SNetosP.Show 1
End Sub


Private Sub StoM_Click()
    Stocks.Show 1
End Sub

Private Sub SucM_Click()
    Sucursales.Show 1
End Sub

Private Sub tal_Click()
    Permiso = qPermisos(ByVal gbNivel, "PER06")
    If InStr(Permiso, "I") = 0 Then
        MsgBox "No tiene autorización para Imprimir", vbCritical
    Else
        Listado "EmpTalle", CrystalReport1
    End If
End Sub

Private Sub TipM_Click()
    TipoArt.Show 1
End Sub


Private Sub tmm_Click()
    TipoMat.Show 1
End Sub

Private Sub tpt_Click()
    Transport.Show 1
End Sub

Private Sub tt_Click()
    Turnos.Show 1
End Sub

Private Sub VT_Click()
    InfVtas.Show 1
End Sub



