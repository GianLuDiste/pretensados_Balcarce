VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form StockH 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Actualización diaria de Stock Histórico"
   ClientHeight    =   1680
   ClientLeft      =   1785
   ClientTop       =   3570
   ClientWidth     =   4455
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
   HelpContextID   =   9500
   Icon            =   "StockH.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   1680
   ScaleWidth      =   4455
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command3D2 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   3240
      Picture         =   "StockH.frx":0A02
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Cancelar"
      Top             =   840
      Width           =   810
   End
   Begin VB.CommandButton Command3D1 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   3240
      Picture         =   "StockH.frx":0D0C
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Grabar"
      Top             =   360
      Width           =   810
   End
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   480
      TabIndex        =   1
      Top             =   240
      Width           =   2415
      Begin MSMask.MaskEdBox DateText1 
         Height          =   300
         Left            =   960
         TabIndex        =   0
         Top             =   480
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/9999"
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha"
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
         TabIndex        =   2
         Top             =   480
         Width           =   450
      End
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   360
      Top             =   1440
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
      WindowShowRefreshBtn=   -1  'True
   End
End
Attribute VB_Name = "StockH"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Qry As QueryDef
Dim Snp As Recordset
Dim HiStock As Recordset
Private Sub Command3D1_Click()
    EncontroVal = 0
    ValidoDatos
    If EncontroVal = 0 Then
        res = MsgBox("¡El proceso reemplazará los valores del día " & DateText1 & " con los valores actuales! ¿Continúa?", 36)
        If res = 6 Then
            Grabo
        Else
            MsgBox "Proceso cancelado", vbCritical
        End If
    End If
End Sub

Private Sub Command3D2_Click()
    Limpio
    DateText1.SetFocus
End Sub

Private Sub DateText1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If DateText1.Text <> "__/__/____" Then
            If IsDate(DateText1) Then
                Command3D1.SetFocus
            Else
                BorroFechaL DateText1
            End If
        End If
    End If
End Sub

Private Sub Form_Activate()
    DateText1.SetFocus
End Sub

Private Sub Form_Load()
    Set HiStock = DB.OpenRecordset("STOCK HISTORICO")
        HiStock.Index = "Fecha+Art"
    Limpio
End Sub

Private Sub Grabo()
    Set Qry = DB.QueryDefs("Consulta Stocks")
    Set Snp = Qry.OpenRecordset()
    If Snp.RecordCount <> 0 Then
        Snp.MoveFirst
        Do Until Snp.EOF
            'Miro lo que hay
            Hay = Snp("Stock-Act")
            'Actualizo stock histórico
            HiStock.Seek "=", DateText1, Snp("Codigo")
            If HiStock.NoMatch Then
                HiStock.AddNew
                HiStock("Fecha") = DateText1
                HiStock("Articulo") = Snp("Codigo")
                HiStock("Lista") = gListaC
            Else
                HiStock.Edit
            End If
            HiStock("Stock") = Hay
            HiStock.Update
            
            Snp.MoveNext
        Loop
    End If
    MsgBox "Actualización finalizada OK", vbInformation
    Unload Me
End Sub

Private Sub Limpio()
    DateText1 = Date
End Sub

Private Sub ValidoDatos()
    If Not IsDate(DateText1) Then
        EncontroVal = 1
        BorroFechaL DateText1
        DateText1.SetFocus
        Exit Sub
    End If
End Sub

