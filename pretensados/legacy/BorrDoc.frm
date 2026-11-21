VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Begin VB.Form BorrDoc 
   Appearance      =   0  'Flat
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Eliminación de Documentos"
   ClientHeight    =   5835
   ClientLeft      =   1095
   ClientTop       =   1485
   ClientWidth     =   9255
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H80000008&
   Icon            =   "BorrDoc.frx":0000
   LinkTopic       =   "Form2"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5835
   ScaleWidth      =   9255
   StartUpPosition =   2  'CenterScreen
   Begin MSDBGrid.DBGrid DBGrid1 
      Height          =   3975
      Left            =   360
      OleObjectBlob   =   "BorrDoc.frx":030A
      TabIndex        =   1
      Top             =   600
      Width           =   8415
   End
   Begin VB.Frame Frame2 
      Height          =   855
      Left            =   360
      TabIndex        =   2
      Top             =   4560
      Width           =   8415
      Begin VB.TextBox Text1 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   960
         Locked          =   -1  'True
         TabIndex        =   7
         Text            =   "Text1"
         Top             =   360
         Width           =   4815
      End
      Begin VB.CommandButton Command3D2 
         Appearance      =   0  'Flat
         Caption         =   "&Cancelar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   492
         Left            =   7080
         TabIndex        =   6
         Top             =   240
         Width           =   1092
      End
      Begin VB.CommandButton Command3D1 
         Appearance      =   0  'Flat
         Caption         =   "&Eliminar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   492
         Left            =   5880
         TabIndex        =   5
         Top             =   240
         Width           =   1092
      End
      Begin VB.TextBox Text2 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   480
         TabIndex        =   3
         Text            =   "0"
         Top             =   360
         Width           =   375
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "#"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   240
         TabIndex        =   4
         Top             =   360
         Width           =   105
      End
   End
   Begin VB.Label Label9 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Documentos no impresos y sin aplicar..."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   360
      TabIndex        =   0
      Top             =   360
      Width           =   2790
   End
End
Attribute VB_Name = "BorrDoc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim fff As Long
Dim Qry As QueryDef
Dim Snp As Recordset
Dim qItF As QueryDef
Dim sItF As Recordset
Dim Remi As Recordset

Dim Permiso As String
Private Sub BorroFA(NDeu)
    'Borro Cabecera, Items y Cta.Cte.
    DB.Execute "Delete * from [FACTURAS] where [NRO-INT] = " & NDeu
    DB.Execute "Delete * from [FACTURAS ITEMS] where [NRO-INT] = " & NDeu
    DB.Execute "Delete * from [CTA CTE] where [NRO-DEUDA] = " & NDeu
    'Desmarco Remitos
    Remi.Index = "Nro-Int"
    qItF!Nro = NDeu
    Set sItF = qItF.OpenRecordset(dbOpenSnapshot)
    If sItF.RecordCount > 0 Then
        sItF.MoveFirst
        Do Until sItF.EOF
            If sItF("Nro-Rem") <> 0 Then
                Remi.Seek "=", sItF("Nro-Rem")
                If Not Remi.NoMatch Then
                    Remi.Edit
                    Remi("Estado") = "P"
                    Remi.Update
                End If
            End If
            sItF.MoveNext
        Loop
    End If
    MsgBox "Documento eliminado OK", 64
End Sub

Private Sub BorroN(NDeu)
    DB.Execute "Delete * from [FACTURAS] where [NRO-INT] = " & NDeu
    DB.Execute "Delete * from [FACTURAS ITEMS] where [NRO-INT] = " & NDeu
    DB.Execute "Delete * from [CTA CTE] where [NRO-DEUDA] = " & NDeu
End Sub


Private Sub LlenoGrid()
    Erase Matriz
    mFils = -1
    mCols = 6
    Set Qry = DB.QueryDefs("Documentos a Borrar")
    Set Snp = Qry.OpenRecordset(dbOpenrecordset)
    If Snp.RecordCount > 0 Then
        Snp.MoveLast: Snp.MoveFirst
        mFils = Snp.RecordCount
        ReDim Matriz(mCols, mFils)
        For F = 0 To mFils - 1
            Matriz(0, F) = F + 1
            Matriz(1, F) = Snp("Doc") & " " & Snp("Letra")
            Matriz(2, F) = Snp("Razon-Social")
            Matriz(3, F) = Snp("Nro-Int")
            Matriz(4, F) = Snp("Fecha")
            Matriz(5, F) = Snp("Importe-Neto")
            If F <> mFils - 1 Then Snp.MoveNext
        Next F
        Snp.Close
    Else
        Command3D1.Enabled = False
        MsgBox "Nada para eliminar!", vbExclamation
    End If
    DBGrid1.Refresh
End Sub






Private Sub Command3D1_Click()
    If InStr(Permiso, "B") = 0 Then
        MsgBox "No tiene autorización para dar de Baja", vbCritical
        Exit Sub
    End If
    
    r = MsgBox("¿Confirma la eliminación del documento?", 36)
    If r = 6 Then
        NDeu = Val(Matriz(3, fff))
        Select Case Left(Matriz(1, fff), 2)
            Case "FA"
                BorroFA (NDeu)
            Case "NC", "ND"
                BorroN (NDeu)
        End Select
    End If
    Command3D2_Click
End Sub

Private Sub Command3D2_Click()
    Limpio
    Text2.SetFocus
End Sub



Private Sub DBGrid1_UnboundReadData(ByVal RowBuf As MSDBGrid.RowBuffer, StartLocation As Variant, ByVal ReadPriorRows As Boolean)
    LeoDatos ByVal RowBuf, StartLocation, ByVal ReadPriorRows
End Sub


Private Sub Form_Activate()
    If InStr(Permiso, "C") = 0 Then
        MsgBox "No tiene autorización para Consultar", vbCritical
        Unload Me
    Else
        Text2.SetFocus
    End If
End Sub

Private Sub Form_Load()
    Limpio
    Set Remi = DB.OpenRecordset("Remitos")
    Set qItF = DB.QueryDefs("Items de Factura")
    
    Permiso = qPermisos(ByVal gbNivel, "FAC09")
End Sub

Private Sub Limpio()
    Command3D1.Enabled = False
    Text2 = ""
    Text1 = ""
    LlenoGrid
End Sub






Private Sub Text2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Not IsNumeric(Text2) Then Exit Sub
        X = Val(Text2)       'X = #
        fff = -1
        For k = 0 To mFils - 1
            If Val(Matriz(0, k)) = X Then
                fff = k
                Exit For
            End If
        Next k
        If fff >= 0 Then
            Text1 = Matriz(1, fff) & " - " & Matriz(2, fff) & " - " & Format(Matriz(5, fff), "Currency")
            Command3D1.Enabled = True
            Command3D1.SetFocus
        Else
            Text2 = ""
            Command3D1.Enabled = False
        End If
    End If
End Sub


