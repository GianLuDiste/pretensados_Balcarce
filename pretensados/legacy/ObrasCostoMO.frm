VERSION 5.00
Begin VB.Form ObrasCostoMO 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Costo mano de obra"
   ClientHeight    =   1725
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   3810
   Icon            =   "ObrasCostoMO.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1725
   ScaleWidth      =   3810
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   2880
      Picture         =   "ObrasCostoMO.frx":0A02
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Guardar los cambios"
      Top             =   360
      Width           =   690
   End
   Begin VB.CommandButton Command3D2 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   2880
      Picture         =   "ObrasCostoMO.frx":0A83
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Cancelar las modificaciones"
      Top             =   960
      Width           =   690
   End
   Begin VB.Frame Frame1 
      Caption         =   "[  Costo hora de mano de obra  ]"
      Height          =   1215
      Left            =   240
      TabIndex        =   1
      Top             =   240
      Width           =   2535
      Begin VB.TextBox Text3 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   840
         MaxLength       =   100
         TabIndex        =   0
         Text            =   "Text3"
         Top             =   480
         Width           =   975
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "$"
         Height          =   195
         Left            =   600
         TabIndex        =   2
         Top             =   480
         Width           =   90
      End
   End
End
Attribute VB_Name = "ObrasCostoMO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim ObCos As Recordset
Private Sub Limpiar()
    If Not ObCos.BOF And Not ObCos.EOF Then
        ObCos.MoveFirst
        Text3.Text = Format(ObCos("Costo_hora"), "Fixed")
    Else
        Text3.Text = 0
    End If
End Sub

Private Sub Command3D1_Click()
    If IsNumeric(Text3.Text) Then
        If CDbl(Text3.Text) >= 0 Then
            If ObCos.BOF And ObCos.EOF Then
                ObCos.AddNew
            Else
                ObCos.MoveFirst
                ObCos.Edit
            End If
            ObCos("Costo_hora") = Text3.Text
            ObCos.Update
        End If
    Else
        Text3.Text = 0
        Text3.SetFocus
    End If
    Command3D2_Click
End Sub

Private Sub Command3D2_Click()
    Limpiar
    Text3.SetFocus
End Sub


Private Sub Form_Load()
    Set ObCos = DB.OpenRecordset("Obras_Costo_MO")
    Limpiar
End Sub

Private Sub Text3_GotFocus()
    Text3.SelStart = 0
    Text3.SelLength = Len(Text3.Text)
End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsNumeric(Text3.Text) Then
            If CDbl(Text3.Text) >= 0 Then
                Text3.Text = ADecimal(gbSepDec, Text3.Text)
                Command3D1.SetFocus
            End If
        Else
            Text3 = 0
        End If
    End If
End Sub


