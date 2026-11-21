VERSION 5.00
Begin VB.Form frmMenu 
   BackColor       =   &H00808080&
   Caption         =   "Gestión de Compras"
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
   Begin VB.Menu cmp 
      Caption         =   "Compras"
      Begin VB.Menu OC 
         Caption         =   "Orden de Compra"
      End
      Begin VB.Menu coc 
         Caption         =   "Consulta de OC"
      End
      Begin VB.Menu s1 
         Caption         =   "-"
      End
      Begin VB.Menu ex 
         Caption         =   "Salir"
         Shortcut        =   ^S
      End
   End
End
Attribute VB_Name = "frmMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub coc_Click()
    BusqOC.Show 1
End Sub

Private Sub ex_Click()
    End
End Sub

Private Sub Form_Load()
'    Set DB = OpenDatabase(App.Path & "\Fabrica.mdb")
'    Set IM = OpenDatabase("C:\TMP\Impre.mdb")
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


Private Sub OC_Click()
    frmOC.Show 1
End Sub
