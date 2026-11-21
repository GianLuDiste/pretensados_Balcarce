VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "comctl32.ocx"
Begin VB.Form frmClasArt 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Clasificación de Artículos por Tipo"
   ClientHeight    =   7425
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9075
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7425
   ScaleWidth      =   9075
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&Cancelar"
      Height          =   615
      Left            =   7320
      Picture         =   "frmClasArt.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   240
      Width           =   975
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&Grabar"
      Height          =   615
      Left            =   6240
      Picture         =   "frmClasArt.frx":0BC2
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   240
      Width           =   975
   End
   Begin ComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   255
      Left            =   0
      TabIndex        =   4
      Top             =   7170
      Width           =   9075
      _ExtentX        =   16007
      _ExtentY        =   450
      Style           =   1
      SimpleText      =   ""
      _Version        =   327682
      BeginProperty Panels {0713E89E-850A-101B-AFC0-4210102A8DA7} 
         NumPanels       =   1
         BeginProperty Panel1 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.ComboBox Combo1 
      Height          =   315
      Left            =   1680
      Sorted          =   -1  'True
      TabIndex        =   0
      Text            =   "Combo1"
      Top             =   360
      Width           =   4215
   End
   Begin VB.ListBox List1 
      Columns         =   4
      Height          =   5685
      Left            =   240
      Style           =   1  'Checkbox
      TabIndex        =   1
      Top             =   1320
      Width           =   8535
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Tipo de Artículo :"
      Height          =   195
      Left            =   360
      TabIndex        =   3
      Top             =   360
      Width           =   1230
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Caption         =   " Seleccionar los artículos que pertenezcan al tipo indicado"
      Height          =   255
      Left            =   240
      TabIndex        =   2
      Top             =   1080
      Width           =   8535
   End
End
Attribute VB_Name = "frmClasArt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim tArtic As Recordset
Dim tTipos As Recordset
Dim Articulos As Recordset
Dim ProdElab As String

Dim Permiso As String

Private Sub TagItems()
    tArtic.MoveFirst
    Do Until tArtic.EOF
        'Busco el artículo
        For n = 0 To List1.ListCount - 1
            If List1.ItemData(n) = tArtic("Codigo") Then
                If tArtic("IdTipo_Articulo") = Combo1.Tag Then
                    List1.Selected(n) = True
                Else
                    List1.Selected(n) = False
                End If
            End If
        Next n
        tArtic.MoveNext
    Loop
    List1.Refresh
End Sub

Private Sub TagNone()
    For n = 0 To List1.ListCount - 1
        List1.Selected(n) = False
    Next n
End Sub

Private Sub cmdCancel_Click()
    Limpiar
    Combo1.SetFocus
End Sub

Private Sub cmdOK_Click()
    If InStr(Permiso, "M") = 0 Then
        MsgBox "No tiene autorización para Modificar", vbCritical
        Exit Sub
    End If
    
    
    Articulos.Index = "Codigo"
    If Combo1.Tag = "" Then
        Combo1.SetFocus
        Exit Sub
    Else
        tTipos.Index = "IdTipo_Articulo"
        tTipos.Seek "=", Combo1.Tag
        If Not tTipos.NoMatch Then
            ProdElab = tTipos("Prod_elaborado")
        Else
            ProdElab = "N"
        End If
        
        R = MsgBox("¿Confirma que los artículos seleccionados son del tipo indicado?", 36)
        If R = vbYes Then
            For A = 0 To List1.ListCount - 1
                Articulos.Seek "=", List1.ItemData(A)
                If Not Articulos.NoMatch Then
                    Articulos.Edit
                    If List1.Selected(A) = True Then
                        Articulos("IdTipo_Articulo") = Combo1.Tag
                        Articulos("Prod_elaborado") = ProdElab
                    Else
                        'Si pertenecía a este tipo, se lo borro y sino no lo toco
                        If Articulos("IdTipo_Articulo") = Combo1.Tag Then
                            Articulos("IdTipo_Articulo") = Null
                            Articulos("Prod_elaborado") = "N"
                        End If
                    End If
                    
                    Articulos.Update
                End If
            Next A
        End If
    End If
End Sub

Private Sub Combo1_GotFocus()
    Foco Combo1
End Sub


Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo1, "Articulos_Tipos", "DESCRIPCION", "IDTIPO_ARTICULO", 2, "", tTipos
        If Combo1.Tag <> "" Then
            TagItems
            List1.SetFocus
        Else
            TagNone
        End If
    End If
End Sub


Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Consultar", vbCritical
        Unload Me
    End If
End Sub

Private Sub Form_Load()
    Set tArtic = DB.OpenRecordset("Select Identificacion, Codigo, IdTipo_Articulo from Articulos order by Identificacion")
    Set tTipos = DB.OpenRecordset("Articulos_Tipos")
    Set Articulos = DB.OpenRecordset("Articulos")
    
    Lleno tTipos, Combo1, "Descripcion"
    
    tArtic.MoveFirst
    Do Until tArtic.EOF
        List1.AddItem tArtic("Identificacion")
        List1.ItemData(List1.NewIndex) = tArtic("Codigo")
        tArtic.MoveNext
    Loop
   
    Limpiar
    Permiso = qPermisos(ByVal gbNivel, "CST08")
End Sub


Private Sub Limpiar()
    Combo1.ListIndex = -1
    StatusBar1.SimpleText = ""
    ProdElab = "N"
    TagNone
End Sub

Private Sub List1_Click()
    StatusBar1.SimpleText = List1.List(List1.ListIndex) & " - Id: " & List1.ItemData(List1.ListIndex)
End Sub


