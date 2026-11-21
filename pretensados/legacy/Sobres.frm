VERSION 5.00
Begin VB.Form Sobres 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Impresión de sobres"
   ClientHeight    =   3150
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6930
   Icon            =   "Sobres.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3150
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
         TabIndex        =   4
         Text            =   "Text3"
         Top             =   1920
         Width           =   5415
      End
      Begin VB.TextBox Text2 
         DataField       =   "DIRECCION"
         DataSource      =   "Data1"
         Height          =   285
         Left            =   360
         TabIndex        =   3
         Text            =   "Text2"
         Top             =   1560
         Width           =   5415
      End
      Begin VB.TextBox Text1 
         DataField       =   "RAZON-SOCIAL"
         DataSource      =   "Data1"
         Height          =   285
         Left            =   360
         TabIndex        =   2
         Text            =   "Text1"
         Top             =   1200
         Width           =   5415
      End
      Begin VB.Data Data1 
         Caption         =   "Clientes"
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
         RecordSource    =   "CLIENTES"
         Top             =   600
         Width           =   3495
      End
      Begin VB.OLE OLE1 
         BackStyle       =   0  'Transparent
         BorderStyle     =   0  'None
         Class           =   "Word.Document.8"
         DataSource      =   "Data1"
         DisplayType     =   1  'Icon
         Height          =   930
         Left            =   4080
         OleObjectBlob   =   "Sobres.frx":0A02
         SizeMode        =   2  'AutoSize
         SourceDoc       =   "C:\sistemas\fabrica\sobres.doc"
         TabIndex        =   1
         Top             =   240
         Width           =   1650
      End
   End
End
Attribute VB_Name = "Sobres"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    Data1.DatabaseName = DataPath & "pretbalcarce.MDB"
    Data1.RecordSource = "Select CLIENTES.CODIGO, CLIENTES.[RAZON-SOCIAL], CLIENTES.DIRECCION, CIUDADES.DESCRIPCION, CLIENTES.[COD-POSTAL] from CLIENTES left join CIUDADES on CLIENTES.LOCALIDAD = CIUDADES.CODIGO order by CLIENTES.[RAZON-SOCIAL]"
    Data1.Refresh
    Text1.Refresh
    Text2.Refresh
    Text3.Refresh
    OLE1.CreateLink DataPath & "Sobres.doc"
End Sub


