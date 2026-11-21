VERSION 5.00
Begin VB.Form SobresP 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Impresión de sobres (Proveedores)"
   ClientHeight    =   3195
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6930
   Icon            =   "SobresP.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3195
   ScaleWidth      =   6930
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   2535
      Left            =   360
      TabIndex        =   0
      Top             =   240
      Width           =   6135
      Begin VB.TextBox Text3 
         DataField       =   "DESCRIPCION"
         DataSource      =   "Data1"
         Height          =   285
         Left            =   360
         TabIndex        =   3
         Text            =   "Text3"
         Top             =   1920
         Width           =   5415
      End
      Begin VB.TextBox Text2 
         DataField       =   "DIRECCION"
         DataSource      =   "Data1"
         Height          =   285
         Left            =   360
         TabIndex        =   2
         Text            =   "Text2"
         Top             =   1560
         Width           =   5415
      End
      Begin VB.TextBox Text1 
         DataField       =   "RAZON-SOCIAL"
         DataSource      =   "Data1"
         Height          =   285
         Left            =   360
         TabIndex        =   1
         Text            =   "Text1"
         Top             =   1200
         Width           =   5415
      End
      Begin VB.Data Data1 
         Caption         =   "Proveedores"
         Connect         =   "Access 2000;"
         DatabaseName    =   "C:\Sistemas\PretBalcarce\PretBalcarce.mdb"
         DefaultCursorType=   0  'DefaultCursor
         DefaultType     =   2  'UseODBC
         Exclusive       =   0   'False
         Height          =   345
         Left            =   360
         Options         =   0
         ReadOnly        =   0   'False
         RecordsetType   =   2  'Snapshot
         RecordSource    =   "PROVEEDORES"
         Top             =   600
         Width           =   3495
      End
      Begin VB.OLE OLE1 
         BackStyle       =   0  'Transparent
         BorderStyle     =   0  'None
         Class           =   "Word.Document.8"
         DisplayType     =   1  'Icon
         Height          =   930
         Left            =   4320
         SizeMode        =   2  'AutoSize
         SourceDoc       =   "C:\Sistemas\Pretbalcarce\sobresp.doc"
         TabIndex        =   4
         Top             =   240
         UpdateOptions   =   2  'Manual
         Width           =   1650
      End
   End
End
Attribute VB_Name = "SobresP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    Data1.DatabaseName = DataPath & "pretbalcarce.mdb"
    Data1.RecordSource = "Select PROVEEDORES.CODIGO, PROVEEDORES.[RAZON-SOCIAL], PROVEEDORES.DIRECCION, CIUDADES.DESCRIPCION, PROVEEDORES.[COD-POSTAL] from PROVEEDORES left join CIUDADES on PROVEEDORES.LOCALIDAD = CIUDADES.CODIGO order by PROVEEDORES.[RAZON-SOCIAL]"
    Data1.Refresh
    Text1.Refresh
    Text2.Refresh
    Text3.Refresh
    OLE1.CreateLink DataPath & "SobresP.doc"
End Sub


