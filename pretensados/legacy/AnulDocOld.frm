VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form AnulDoc 
   Caption         =   "Anulación de documentos impresos"
   ClientHeight    =   4200
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3720
   Icon            =   "AnulDoc.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4200
   ScaleWidth      =   3720
   StartUpPosition =   3  'Windows Default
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
      Left            =   2040
      Sorted          =   -1  'True
      TabIndex        =   1
      Text            =   "Combo2"
      Top             =   960
      Width           =   1095
   End
   Begin MSMask.MaskEdBox DateText1 
      Height          =   255
      Left            =   2040
      TabIndex        =   4
      Top             =   2640
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   450
      _Version        =   327680
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Cancelar"
      Height          =   495
      Left            =   1920
      TabIndex        =   6
      Top             =   3360
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Anular"
      Height          =   495
      Left            =   533
      TabIndex        =   5
      Top             =   3360
      Width           =   1215
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Left            =   2040
      TabIndex        =   3
      Text            =   "Text2"
      Top             =   2280
      Width           =   1095
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Left            =   2040
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   1920
      Width           =   1095
   End
   Begin VB.Line Line1 
      BorderColor     =   &H0000FFFF&
      X1              =   600
      X2              =   3120
      Y1              =   1560
      Y2              =   1560
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      Caption         =   "Fecha Anulación"
      ForeColor       =   &H8000000D&
      Height          =   195
      Left            =   593
      TabIndex        =   11
      Top             =   2640
      Width           =   1200
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Sucursal"
      ForeColor       =   &H8000000D&
      Height          =   195
      Left            =   660
      TabIndex        =   10
      Top             =   960
      Width           =   615
   End
   Begin VB.Label Label3 
      Caption         =   "Tipo Documento    ( FA / NC / ND )"
      ForeColor       =   &H8000000D&
      Height          =   495
      Left            =   660
      TabIndex        =   9
      Top             =   360
      Width           =   1335
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "hasta Nº impreso"
      ForeColor       =   &H8000000D&
      Height          =   195
      Left            =   593
      TabIndex        =   8
      Top             =   2280
      Width           =   1200
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Anular desde Nº"
      ForeColor       =   &H8000000D&
      Height          =   195
      Left            =   593
      TabIndex        =   7
      Top             =   1920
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
Sub Limpio()
    Call BorroFechaL(DateText1)
    Combo1.ListIndex = -1
    Combo2.Text = "": Combo2.Tag = ""
    
    Text1 = ""
    Text2 = ""
End Sub

Private Sub ValidoDatos()
    If Combo1.ListIndex = -1 Then
        EncontroVal = 1
        Combo1.SetFocus
        Exit Sub
    End If
    Call Valido(Me, Sucu, "Descripcion", Combo2.Text, "Codigo", Combo2)
    If EncontroVal = 1 Then
        Combo2.Text = ""
        Combo2.Tag = ""
        Combo2.SetFocus
        Exit Sub
    End If
    If Not IsDate(DateText1) Then
        EncontroVal = 1
        Call BorroFechaL(DateText1)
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
    Call Foco(Combo1)
End Sub


Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Combo1.ListIndex >= 0 Then Combo2.SetFocus
    End If
End Sub


Private Sub Combo2_GotFocus()
    Call Foco(Combo2)
End Sub


Private Sub Combo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BCombo(Me, Combo2, "Sucursales", "Descripcion", "Codigo", 2, "", Sucu) '<<<
        If Combo2.Tag <> "" Then Text1.SetFocus
    End If
End Sub


Private Sub Command1_Click()
    EncontroVal = 0
    Call ValidoDatos
    If EncontroVal = 0 Then
        Set Qry = DB.QueryDefs("Documentos a Anular")
        Qry!Do = Left(Combo1, 2)
        Qry!Let = Right(Combo1, 1)
        Qry!Suc = Combo2.Tag
        Qry!N1 = Val(Text1)
        Qry!N2 = Val(Text2)
        Set Snp = Qry.OpenRecordset(dbOpenSnapshot)
        If Snp.RecordCount > 0 Then
            Snp.MoveLast: Snp.MoveFirst
            Do Until Snp.EOF
                NImp = 0
                Prx = 0
                'Borro nro. impreso
                Fact.Index = "Nro-Int"
                Fact.Seek "=", Snp("Nro-Int")
                If Not Fact.NoMatch Then
                    NImp = Fact("Nro-Fac")
                    Fact.Edit
                    Fact("Nro-Fac") = 0
                    Fact.Update
                End If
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
                Fact("Sucursal") = Combo2.Tag
                Fact("Nro-Fac") = NImp
                Fact.Update
                '-----------
                Snp.MoveNext
            Loop
        Else
            MsgBox "No existen facturas, o han sido cobradas", 16
        End If
    End If
End Sub

Private Sub Command2_Click()
    Call Limpio
    Combo1.SetFocus
End Sub

Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(DateText1) Then
            Command1.SetFocus
        Else
            Call BorroFechaL(DateText1)
        End If
    End If
End Sub


Private Sub Form_Activate()
    Combo1.SetFocus
End Sub

Private Sub Form_Load()
    Call CentraForm(Me)
    Call Limpio
    Set Sucu = DB.OpenRecordset("Sucursales")
    Set Fact = DB.OpenRecordset("Facturas")
    Set Cont = DB.OpenRecordset("Contador Facturas")
    
    Call Lleno(Sucu, Combo2, "Descripcion")
    Combo1.AddItem "FA A": Combo1.AddItem "FA B": Combo1.AddItem "FA X"
    Combo1.AddItem "NC A": Combo1.AddItem "NC B": Combo1.AddItem "NC X"
    Combo1.AddItem "ND A": Combo1.AddItem "ND B": Combo1.AddItem "ND X"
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






