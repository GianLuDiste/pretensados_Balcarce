VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.1#0"; "COMCTL32.OCX"
Begin VB.Form Form1 
   Caption         =   "Pipí Cucú"
   ClientHeight    =   4050
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7560
   LinkTopic       =   "Form1"
   ScaleHeight     =   4050
   ScaleWidth      =   7560
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command2 
      Caption         =   "Borrar nodo"
      Height          =   735
      Left            =   5400
      TabIndex        =   2
      Top             =   2760
      Width           =   1575
   End
   Begin VB.CommandButton Command4 
      Caption         =   "Editar nuevo nodo"
      Height          =   735
      Left            =   5400
      TabIndex        =   4
      Top             =   2040
      Width           =   1575
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Agregar nodo"
      Height          =   735
      Left            =   5400
      TabIndex        =   3
      Top             =   1320
      Width           =   1575
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Llenar árbol"
      Height          =   735
      Left            =   5400
      TabIndex        =   1
      Top             =   240
      Width           =   1575
   End
   Begin ComctlLib.TreeView TV1 
      DragIcon        =   "Form1.frx":0000
      Height          =   3255
      Left            =   480
      TabIndex        =   0
      Top             =   240
      Width           =   4695
      _ExtentX        =   8281
      _ExtentY        =   5741
      _Version        =   327680
      LabelEdit       =   1
      LineStyle       =   1
      Style           =   7
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim mNode As Node       'Declaro una variable de tipo Node para crear todos los nodos
Dim Indice As Integer
Dim InDrag As Boolean   'Indicador de operación de arrastrar y colocar
Dim NodX As Object      'Elemento que se arrastra

Dim OC As Recordset
Dim qItems As QueryDef
Dim sItems As Recordset

Private Sub Command1_Click()
    'Borro todos los nodos excepto el raíz
    For i = TV1.Nodes.Count To 2 Step -1
        TV1.Nodes.Remove i
    Next i
    
    'Ahora lleno el árbol, creando un nodo para cada registro
    OC.MoveFirst
    Do Until OC.EOF
        'El valor del argumento del método Add representa el Index
        'del nodo al que se le agregan nodos secundario
        'Como en este caso vale 1, todos los nodos que se agregan
        'serán nodos secundarios del primer nodo (raíz),
        Set mNode = TV1.Nodes.Add(1, tvwChild)
        'La variable mNode referencia al nodo recién creado, con lo cual
        'la puedo usar para definir sus propiedades (por ej, el texto y el tag)
        mNode.Text = "OC Nº " & Format(OC("Numero"), "00000")
        mNode.Tag = OC("Nro-Int")
        'A Key se le asigna un ID único
        mNode.Key = OC("Nro-Int") & " ID"
                
        'Ahora voy a agregar los ítems (como nodos secundarios del nodo creado)
        
        'Antes de poder agregar un nodo a mNode tengo que asignar
        'a una variable el valor de la propiedad Index de mNode...
        Indice = mNode.Index
        '... para poder usar esa variable en el método Add
        'para agregar nodos secundarios al Node actual.
        
        Set qItems = DB.QueryDefs("Items de la OC")
        'Agrego sólo los ítems del mismo código
        qItems!Nro = OC("Nro-Int")
        Set sItems = qItems.OpenRecordset
        If sItems.RecordCount > 0 Then
            sItems.MoveFirst
            Do Until sItems.EOF
                'La constante tvwChild especifica que el nuevo nodo es un nodo secundario
                'del nodo indicado como primer argumento
                Set mNode = TV1.Nodes.Add(Indice, tvwChild)
                'mNode.Text = "Artículo: " & Items("Articulo") & " Cant.: " & Items("Cantidad")
                mNode.Text = sItems("Cantidad") & "  " & sItems("Identificacion") & "  $ " & sItems("Imp-Unit")
                sItems.MoveNext
            Loop
        End If
        'Paso al siguiente registro del primer nivel
        OC.MoveNext
    Loop
    'Expando el nodo raíz para mostrar los subnodos
    TV1.Nodes(1).Expanded = True
End Sub

Private Sub Command2_Click()
    'Si el nodo seleccionado pertenece al último nivel, lo borra.
    If TV1.SelectedItem.Children = 0 Then
        TV1.Nodes.Remove TV1.SelectedItem.Index
    End If
End Sub


Private Sub Command3_Click()
    'Si el nodo seleccionado pertenece al nivel primario, agrega un subnodo.
    If TV1.SelectedItem.Index = 1 Then Exit Sub
    If TV1.SelectedItem.Parent = TV1.SelectedItem.Root Then
        Set mNode = TV1.Nodes.Add(TV1.SelectedItem.Index, tvwChild)
        mNode.Text = "Nuevo nodo"
        'Expando el nodo padre para que se vea el nuevo nodo
        mNode.Parent.Expanded = True
    End If
End Sub


Private Sub Command4_Click()
    'Si es un nuevo nodo le permito editar la etiqueta
    If TV1.SelectedItem.Text = "Nuevo nodo" Then
        TV1.StartLabelEdit
    End If
End Sub


Private Sub Form_Load()
    Set OC = DB.OpenRecordset("Ordenes Compra")
    Set Items = DB.OpenRecordset("OC Items")
    
    'Creo el primer nodo
    Set mNode = TV1.Nodes.Add()
    mNode.Text = "Ordenes de Compra"
End Sub


Private Sub TV1_AfterLabelEdit(Cancel As Integer, NewString As String)
    'Si no ingresó nada cancelo
    If Len(NewString) = 0 Then
        Cancel = True
    End If
End Sub

Private Sub TV1_DragDrop(Source As Control, x As Single, y As Single)
    If TV1.DropHighlight Is Nothing Then
        Set TV1.DropHighlight = Nothing
        InDrag = False
        Exit Sub
    Else
        'Si lo soltó sobre un nodo de primer nivel anulo el drag
        If TV1.DropHighlight.Children > 0 Then
            Set TV1.DropHighlight = Nothing
            InDrag = False
            Exit Sub
        End If
        If NodX = TV1.DropHighlight Then Exit Sub
        '---------------
        'Agrego el nodo que arrastré
        'Lo coloco debajo del que quedó seleccionado al soltar
        Set mNode = TV1.Nodes.Add(TV1.DropHighlight, tvwNext)
        mNode.Text = NodX.Text
        'y lo borro de su posición anterior
        TV1.Nodes.Remove NodX.Index
        '---------------
        'Fin del drag&drop
        Set TV1.DropHighlight = Nothing
        InDrag = False
    End If
End Sub

Private Sub TV1_DragOver(Source As Control, x As Single, y As Single, State As Integer)
    If InDrag = True Then
        'Establece las coordenadas del mouse en DropHighlight
        Set TV1.DropHighlight = TV1.HitTest(x, y)
    End If
End Sub


Private Sub TV1_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    Set NodX = TV1.SelectedItem     'Elemento arrastrado
End Sub


Private Sub TV1_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    If TV1.SelectedItem = TV1.SelectedItem.Root Then Exit Sub
    If Button = vbLeftButton Then   'Indica una operación de arrastre
        If TV1.SelectedItem.Parent = TV1.SelectedItem.Root Then Exit Sub
        'Marco el indicador como verdadero
        InDrag = True
        'Arrastre
        TV1.Drag vbBeginDrag
    End If
End Sub


