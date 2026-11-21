VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form AnulDoc 
   Caption         =   "Anulación de documentos impresos"
   ClientHeight    =   4665
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5880
   Icon            =   "AnulDoc.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4665
   ScaleWidth      =   5880
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command2 
      Appearance      =   0  'Flat
      Caption         =   "Cancelar"
      Height          =   615
      Left            =   3000
      Picture         =   "AnulDoc.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Cancelar las modificaciones"
      Top             =   3720
      Width           =   1290
   End
   Begin VB.Frame Frame1 
      Height          =   1215
      Left            =   600
      TabIndex        =   12
      Top             =   2280
      Width           =   4695
      Begin VB.OptionButton Option1 
         Caption         =   "Anular el documento para reimprimir"
         Height          =   255
         Left            =   840
         TabIndex        =   14
         Top             =   360
         Width           =   3375
      End
      Begin VB.OptionButton Option2 
         Caption         =   "Sólo anular (no se volverá a imprimir)"
         Height          =   255
         Left            =   840
         TabIndex        =   13
         Top             =   720
         Width           =   3255
      End
   End
   Begin VB.ComboBox Combo1 
      Appearance      =   0  'Flat
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   2040
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   360
      Width           =   1095
   End
   Begin VB.ComboBox Combo2 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   4200
      Sorted          =   -1  'True
      TabIndex        =   1
      Text            =   "Combo2"
      Top             =   360
      Width           =   1095
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   255
      Left            =   2040
      TabIndex        =   4
      Top             =   1800
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   450
      _Version        =   393216
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Anular"
      Height          =   615
      Left            =   1639
      TabIndex        =   5
      Top             =   3720
      Width           =   1215
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Left            =   4200
      TabIndex        =   3
      Text            =   "Text2"
      Top             =   1320
      Width           =   1095
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Left            =   2040
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   1320
      Width           =   1095
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00C0FFFF&
      X1              =   600
      X2              =   5280
      Y1              =   960
      Y2              =   960
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      Caption         =   "Fecha Anulación"
      ForeColor       =   &H00404040&
      Height          =   195
      Left            =   600
      TabIndex        =   11
      Top             =   1800
      Width           =   1200
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Sucursal"
      ForeColor       =   &H00404040&
      Height          =   195
      Left            =   3360
      TabIndex        =   10
      Top             =   360
      Width           =   615
   End
   Begin VB.Label Label3 
      Caption         =   "Tipo Documento    ( FA / NC / ND )"
      ForeColor       =   &H00404040&
      Height          =   495
      Left            =   660
      TabIndex        =   9
      Top             =   360
      Width           =   1335
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "hasta Nº"
      ForeColor       =   &H00404040&
      Height          =   195
      Left            =   3360
      TabIndex        =   8
      Top             =   1320
      Width           =   615
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Anular desde Nº"
      ForeColor       =   &H00404040&
      Height          =   195
      Left            =   600
      TabIndex        =   7
      Top             =   1320
      Width           =   1155
   End
End
Attribute VB_Name = "AnulDoc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Sucu As Recordset
Dim Fact As Recordset
Dim Cont As Recordset

Dim Permiso As String
Sub Limpio()
    BorroFechaL DateText1
    Combo1.ListIndex = -1
    Combo2.Text = "": Combo2.Tag = ""
    
    Text1 = ""
    Text2 = ""
    Option1.Value = True
End Sub

Private Sub ValidoDatos()
    If Combo1.ListIndex = -1 Then
        EncontroVal = 1
        Combo1.SetFocus
        Exit Sub
    End If
    Valido Me, Sucu, "Descripcion", Combo2.Text, "Codigo", Combo2
    If EncontroVal = 1 Then
        Combo2.Text = ""
        Combo2.Tag = ""
        Combo2.SetFocus
        Exit Sub
    End If
    If Not IsDate(DateText1) Then
        EncontroVal = 1
        BorroFechaL DateText1
        DateText1.SetFocus
        Exit Sub
    End If
    If Not IsNumeric(Text1) Then
        EncontroVal = 1
        Text1 = ""
        Text1.SetFocus
        Exit Sub
    End If
    If Not IsNumeric(Text2) Then
        EncontroVal = 1
        Text2 = ""
        Text2.SetFocus
        Exit Sub
    Else
        If Val(Text2) < Val(Text1) Then
            EncontroVal = 1
            Text2 = ""
            Text2.SetFocus
            Exit Sub
        End If
    End If
End Sub

Private Sub Combo1_GotFocus()
    Foco Combo1
End Sub


Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo1.ListIndex >= 0 Then Combo2.SetFocus
    End If
End Sub


Private Sub Combo2_GotFocus()
    Foco Combo2
End Sub


Private Sub Combo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BCombo Me, Combo2, "Sucursales", "Descripcion", "Codigo", 2, "", Sucu
        If Combo2.Tag <> "" Then Text1.SetFocus
    End If
End Sub


Private Sub Command1_Click()
    If InStr(Permiso, "M") = 0 Then
        MsgBox "No tiene autorización para Modificar", vbCritical
        Exit Sub
    End If
    Fact.Index = "Nro-Int"
    
    EncontroVal = 0
    ValidoDatos
    If EncontroVal = 0 Then
        Set Qry = DB.QueryDefs("Documentos a Anular")
        Qry!Do = Left(Combo1, 2)
        Qry!Let = Right(Combo1, 1)
        Qry!Suc = Combo2.Text
        Qry!N1 = Val(Text1)
        Qry!N2 = Val(Text2)
        Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
        If Snp.RecordCount > 0 Then
            Snp.MoveLast: Snp.MoveFirst
            Do Until Snp.EOF
                NImp = 0
                Prx = 0
                
                Fact.Seek "=", Snp("Nro-Int")
                If Not Fact.NoMatch Then
                    If Option1.Value = True Then
                        'Anular para reimprimir --------------------------
                        'Se deja una igual para volver a imprimir
                        'y se agrega como anulada la que ya estaba impresa
                        NImp = Fact("Nro-Fac")
                        'Borro el nro. impreso
                        Fact.Edit
                        Fact("Nro-Fac") = 0
                        Fact.Update
                    
                        'Grabo una nueva como anulada
                        Cont.MoveFirst
                        Prx = Cont("Ultimo") + 1
                        Cont.Edit
                        Cont("Ultimo") = Prx
                        Cont.Update
                        
                        Fact.AddNew
                        Fact("Nro-Int") = Prx
                        Fact("Cliente") = 0
                        Fact("Estado") = "A"
                        Fact("Fecha") = DateText1
                        Fact("Doc") = Left(Combo1, 2)
                        Fact("Letra") = Right(Combo1, 1)
                        Fact("Sucursal") = Combo2.Text
                        Fact("Nro-Fac") = NImp
                        Fact.Update
                            
                    Else
                        'Sólo anular
                        'Se anula y se borra de la cta. cte.

                        Fact.Edit
                        Fact("Cliente") = 0
                        Fact("Estado") = "A"
                        Fact("Importe-Total") = 0
                        Fact("Porc-IVA") = 0
                        Fact("Importe-IVA") = 0
                        Fact("Importe-Neto") = 0
                        Fact("Porc-IIBB") = 0
                        Fact("Importe-IIBB") = 0
                        Fact.Update
                           
                        DB.Execute "Delete * from [FACTURAS ITEMS] where [NRO-INT] = " & Snp("Nro-Int")
                        DB.Execute "Delete * from [CTA CTE] where [NRO-DEUDA] = " & Snp("Nro-Int")
                    End If
                End If
            
                Snp.MoveNext
            Loop
        Else
            MsgBox "No existen facturas, o han sido cobradas", 16
        End If
    End If
End Sub

Private Sub Command2_Click()
    Limpio
    Combo1.SetFocus
End Sub

Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateText1) Then
            Command1.SetFocus
        Else
            BorroFechaL DateText1
        End If
    End If
End Sub


Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Consultar", vbCritical
        Unload Me
    Else
        Combo1.SetFocus
    End If
End Sub

Private Sub Form_Load()
    Limpio
    Set Sucu = DB.OpenRecordset("Sucursales")
    Set Fact = DB.OpenRecordset("Facturas")
    Set Cont = DB.OpenRecordset("Contador Facturas")
    
    Lleno Sucu, Combo2, "Descripcion"
    Combo1.AddItem "FA A": Combo1.AddItem "FA B": Combo1.AddItem "FA X"
    Combo1.AddItem "NC A": Combo1.AddItem "NC B": Combo1.AddItem "NC X"
    Combo1.AddItem "ND A": Combo1.AddItem "ND B": Combo1.AddItem "ND X"
    
    Permiso = qPermisos(ByVal gbNivel, "FAC08")
End Sub




Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text1 = "" Then Exit Sub
        If Not IsNumeric(Text1) Then
            Text1 = ""
        Else
            Text1 = Format(Text1, "00000000")
            Text2.SetFocus
        End If
    End If
End Sub


Private Sub Text2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text2 = "" Then Exit Sub
        If Not IsNumeric(Text2) Then
            Text2 = ""
        Else
            Text2 = Format(Text2, "00000000")
            DateText1.SetFocus
        End If
    End If
End Sub






