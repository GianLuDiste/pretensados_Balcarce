VERSION 5.00
Begin VB.Form frmMenu 
   BackColor       =   &H00808080&
   Caption         =   "Módulo de Costos y Cotizaciones"
   ClientHeight    =   5625
   ClientLeft      =   165
   ClientTop       =   735
   ClientWidth     =   7095
   Icon            =   "frmMenu.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5625
   ScaleWidth      =   7095
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.Menu gen 
      Caption         =   "General"
      Begin VB.Menu clasif 
         Caption         =   "Clasificar artículos"
      End
      Begin VB.Menu listA 
         Caption         =   "Listado de artículos"
      End
      Begin VB.Menu s1 
         Caption         =   "-"
      End
      Begin VB.Menu ex 
         Caption         =   "Salir"
         Shortcut        =   ^S
      End
   End
   Begin VB.Menu cosm 
      Caption         =   "Costos"
      Begin VB.Menu cmat 
         Caption         =   "Materiales e Insumos"
      End
      Begin VB.Menu cmo 
         Caption         =   "Mano de obra"
      End
      Begin VB.Menu cca 
         Caption         =   "Cómputo de costos"
         Begin VB.Menu ccaj 
            Caption         =   "Anclajes"
         End
         Begin VB.Menu ccbar 
            Caption         =   "Barrales"
         End
         Begin VB.Menu ccbs 
            Caption         =   "Bases"
         End
         Begin VB.Menu cccnf 
            Caption         =   "Cenefas"
         End
         Begin VB.Menu ccc 
            Caption         =   "Columnas"
         End
         Begin VB.Menu cccr 
            Caption         =   "Crucetas Retención"
         End
         Begin VB.Menu ccd 
            Caption         =   "Dados"
         End
         Begin VB.Menu cclj 
            Caption         =   "Lajas"
         End
         Begin VB.Menu ccmns 
            Caption         =   "Ménsulas"
         End
         Begin VB.Menu ccmj 
            Caption         =   "Mojones"
         End
         Begin VB.Menu ccmd 
            Caption         =   "Módulos"
         End
         Begin VB.Menu ccpf 
            Caption         =   "Perfiles"
         End
         Begin VB.Menu ccpi 
            Caption         =   "Pilares"
         End
         Begin VB.Menu ccpt 
            Caption         =   "Plataformas"
         End
         Begin VB.Menu ccpo 
            Caption         =   "Postes"
         End
         Begin VB.Menu cctm 
            Caption         =   "Tapas Módulos"
         End
         Begin VB.Menu ccvg 
            Caption         =   "Vigas"
         End
         Begin VB.Menu ccv 
            Caption         =   "Vínculos"
         End
      End
      Begin VB.Menu icpm 
         Caption         =   "Informe de costos de producción mensual"
      End
   End
   Begin VB.Menu cotm 
      Caption         =   "Cotizaciones"
      Begin VB.Menu mC_C 
         Caption         =   "Cotizaciones"
      End
   End
End
Attribute VB_Name = "frmMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False



Private Sub ccaj_Click()
    frmAnclajes.Show 1
End Sub

Private Sub ccbar_Click()
    frmBarrales.Show 1
End Sub


Private Sub ccbs_Click()
    frmBases.Show 1
End Sub

Private Sub ccc_Click()
    frmComputo.Show 1
End Sub

Private Sub cccnf_Click()
    frmCenefas.Show 1
End Sub


Private Sub cccr_Click()
    frmCrucRet.Show 1
End Sub

Private Sub ccd_Click()
    frmDados.Show 1
End Sub

Private Sub cclj_Click()
    frmLajas.Show 1
End Sub

Private Sub ccmd_Click()
    frmModulos.Show 1
End Sub

Private Sub ccmj_Click()
    frmMojones.Show 1
End Sub

Private Sub ccmns_Click()
    frmMensulas.Show 1
End Sub

Private Sub ccpf_Click()
    frmPerfiles.Show 1
End Sub

Private Sub ccpi_Click()
    frmPilares.Show 1
End Sub

Private Sub ccpo_Click()
    frmPostes.Show 1
End Sub

Private Sub ccpt_Click()
    frmPlataf.Show 1
End Sub

Private Sub cctm_Click()
    frmTapaMod.Show 1
End Sub

Private Sub ccv_Click()
    frmVinculos.Show 1
End Sub

Private Sub ccvg_Click()
    frmVigas.Show 1
End Sub

Private Sub clasif_Click()
    frmClasArt.Show 1
End Sub

Private Sub cmat_Click()
    frmMaterial.Show 1
End Sub



Private Sub cmo_Click()
    frmCostoMO.Show 1
End Sub

Private Sub cotm_Click()

End Sub

Private Sub ex_Click()
    End
End Sub

Private Sub Form_Load()
    n = Format(123.45, "Fixed")
    gbSepDec = Mid(n, 4, 1)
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


Private Sub icpm_Click()
    InfCosPM.Show 1
End Sub

Private Sub listA_Click()
    rptArtic.Show 1
End Sub


Private Sub mC_C_Click()
    frmCotiz.Show 1
End Sub


