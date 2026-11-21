VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "comctl32.ocx"
Begin VB.Form frmCostoMO 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Costos de Mano de Obra"
   ClientHeight    =   7350
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6480
   Icon            =   "frmCostoMO.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7350
   ScaleWidth      =   6480
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdCancel 
      Height          =   495
      Left            =   3293
      MaskColor       =   &H00FFFFFF&
      Picture         =   "frmCostoMO.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Cancelar las modificaciones"
      Top             =   6720
      Width           =   615
   End
   Begin VB.CommandButton cmdGuard 
      Height          =   495
      Left            =   2573
      MaskColor       =   &H00FFFFFF&
      Picture         =   "frmCostoMO.frx":0614
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Guardar los cambios"
      Top             =   6720
      Width           =   615
   End
   Begin VB.CommandButton Command2 
      Height          =   375
      Left            =   5790
      Picture         =   "frmCostoMO.frx":0EDE
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   6195
      Width           =   375
   End
   Begin VB.CommandButton Command1 
      Height          =   375
      Left            =   5400
      Picture         =   "frmCostoMO.frx":11E8
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   6195
      Width           =   375
   End
   Begin VB.TextBox Text2 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   4200
      TabIndex        =   2
      Text            =   "Text2"
      Top             =   6240
      Width           =   1095
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Left            =   360
      Locked          =   -1  'True
      TabIndex        =   1
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   6240
      Width           =   3735
   End
   Begin ComctlLib.ListView ListView1 
      Height          =   5775
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   6000
      _ExtentX        =   10583
      _ExtentY        =   10186
      View            =   3
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      _Version        =   327682
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      NumItems        =   0
   End
End
Attribute VB_Name = "frmCostoMO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim tArTip As Recordset
Dim Tipos As Recordset
Dim xIt As Variant

Dim Permiso As String
Private Sub FillList()
   'Vacío la lista
   For T = ListView1.ListItems.Count To 1 Step -1
    ListView1.ListItems.Remove (T)
   Next T

   ' Declaro una variable para agregar objetos ListItem.
   Dim itmX As ListItem

   ' Mientras el registro no sea el último, agrego un objeto ListItem.
   ' Utilizo el campo Descripcion para el texto del objeto ListItem,
   ' el campo ID para el SubItem(1) y el campo Costo para el SubItem(2)

   'Nro = 1
   While Not tArTip.EOF
      Set itmX = ListView1.ListItems.Add(, , tArTip!Descripcion)
      If Not IsNull(tArTip!IdTipo_Articulo) Then itmX.SubItems(1) = CStr(tArTip!IdTipo_Articulo)
      If Not IsNull(tArTip!Costo_MObra) Then itmX.SubItems(2) = Format(tArTip!Costo_MObra, "###,##0.000")
    '  itmX.Key = "K" & Format$(Nro)
      tArTip.MoveNext
     ' Nro = Nro + 1
   Wend
   ListView1.Refresh
End Sub


Private Sub Limpiar()
    xIt = -1
    Text1 = ""
    Text2 = ""
    FillList
End Sub

Private Sub cmdCancel_Click()
    tArTip.Requery
    Limpiar
End Sub

Private Sub cmdGuard_Click()
    If InStr(Permiso, "M") = 0 Then
        MsgBox "No tiene autorización para Modificar", vbCritical
        Exit Sub
    End If
    
    
    Tipos.Index = "IdTipo_Articulo"
    r = MsgBox("¿Confirma la actualización de los costos?", 36)
    If r = vbYes Then
        For T = 1 To ListView1.ListItems.Count
            Tipos.Seek "=", ListView1.ListItems(T).SubItems(1)
            If Not Tipos.NoMatch Then
                Tipos.Edit
                Tipos("Costo_MObra") = ListView1.ListItems(T).SubItems(2)
                Tipos.Update
            End If
        Next T
    End If
    tArTip.Requery
    Limpiar
End Sub


Private Sub Command1_Click()
    If Text2 <> "" Then
        If IsNumeric(Text2) Then
            If xIt <> -1 Then ListView1.ListItems(xIt).SubItems(2) = Text2
            ListView1.SetFocus
        Else
            Text2 = ""
            Text2.SetFocus
        End If
    End If
End Sub

Private Sub Command2_Click()
    xIt = -1
    Text1 = ""
    Text2 = ""
    ListView1.SetFocus
End Sub

Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Consultar", vbCritical
        Unload Me
    End If
End Sub

Private Sub Form_Load()
    Set tArTip = DB.OpenRecordset("Select IdTipo_Articulo, Descripcion, Costo_MObra from Articulos_Tipos order by Descripcion")
    Set Tipos = DB.OpenRecordset("Articulos_Tipos")
    
    ' Agrego los objetos ColumnHeaders
    ListView1.ColumnHeaders.Add , , "Tipo de Artículo", 3000, lvwColumnLeft
    ListView1.ColumnHeaders.Add , , "ID", 0
    ListView1.ColumnHeaders.Add , , "Costo M. Obra", 2000, lvwColumnRight
    ' Asigno a la propiedad View el valor Report.
    ListView1.View = lvwReport

    Limpiar
    
    Permiso = qPermisos(ByVal gbNivel, "CST09")
End Sub


Private Sub ListView1_ItemClick(ByVal Item As ComctlLib.ListItem)
    xIt = Item.Index
    Text1 = Item.Text
    Text2 = Item.SubItems(2)
End Sub


Private Sub Text2_GotFocus()
    Text2.SelStart = 0
    Text2.SelLength = Len(Text2)
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text2 <> "" Then
            If IsNumeric(Text2) Then
                Text2 = Format(Text2, "###,##0.000")
                Command1.SetFocus
            Else
                Text2 = ""
            End If
        End If
    End If
End Sub


