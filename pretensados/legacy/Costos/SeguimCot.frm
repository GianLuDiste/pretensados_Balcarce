VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form SeguimCot 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cotizaciones - Seguimiento"
   ClientHeight    =   3945
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6360
   Icon            =   "SeguimCot.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3945
   ScaleWidth      =   6360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   3855
      Left            =   120
      TabIndex        =   13
      Top             =   0
      Width           =   6135
      Begin VB.Frame Frame1 
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         ForeColor       =   &H00800000&
         Height          =   975
         Left            =   360
         TabIndex        =   20
         Top             =   2520
         Width           =   5415
         Begin VB.OptionButton Option5 
            Caption         =   "Referente pedido de precios"
            ForeColor       =   &H00404040&
            Height          =   375
            Left            =   1800
            TabIndex        =   9
            Top             =   600
            Width           =   3255
         End
         Begin VB.OptionButton Option4 
            Caption         =   "No adjudicada"
            ForeColor       =   &H00404040&
            Height          =   375
            Left            =   0
            TabIndex        =   8
            Top             =   600
            Width           =   1335
         End
         Begin VB.OptionButton Option3 
            Caption         =   "Adjudicada total"
            ForeColor       =   &H00404040&
            Height          =   375
            Left            =   3600
            TabIndex        =   7
            Top             =   240
            Width           =   1815
         End
         Begin VB.OptionButton Option2 
            Caption         =   "Adjudicada parcial"
            ForeColor       =   &H00404040&
            Height          =   375
            Left            =   1800
            TabIndex        =   6
            Top             =   240
            Width           =   1815
         End
         Begin VB.OptionButton Option1 
            Caption         =   "Pendiente"
            ForeColor       =   &H00404040&
            Height          =   375
            Left            =   0
            TabIndex        =   5
            Top             =   240
            Width           =   1215
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Nuevo estado ------------------------------------------------------------------------------------------------"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   0
            TabIndex        =   21
            Top             =   0
            Width           =   5370
         End
      End
      Begin VB.TextBox Text3 
         Height          =   285
         Left            =   360
         Locked          =   -1  'True
         TabIndex        =   4
         Text            =   "Text3"
         Top             =   1920
         Width           =   5415
      End
      Begin VB.TextBox Text6 
         Height          =   285
         Left            =   360
         Locked          =   -1  'True
         TabIndex        =   3
         Text            =   "Text6"
         Top             =   1320
         Width           =   5415
      End
      Begin VB.CommandButton cmdCons 
         Height          =   495
         Left            =   5160
         Picture         =   "SeguimCot.frx":23D2
         Style           =   1  'Graphical
         TabIndex        =   12
         ToolTipText     =   "Consultar"
         Top             =   360
         Width           =   615
      End
      Begin VB.CommandButton cmdCancel 
         Height          =   495
         Left            =   4440
         MaskColor       =   &H00FFFFFF&
         Picture         =   "SeguimCot.frx":2DD4
         Style           =   1  'Graphical
         TabIndex        =   11
         ToolTipText     =   "Cancelar las modificaciones"
         Top             =   360
         Width           =   615
      End
      Begin VB.TextBox Text1 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   285
         Left            =   360
         TabIndex        =   0
         Text            =   "Text1"
         Top             =   480
         Width           =   855
      End
      Begin VB.TextBox Text2 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   285
         Left            =   1560
         TabIndex        =   1
         Text            =   "Text2"
         Top             =   480
         Width           =   375
      End
      Begin VB.CommandButton cmdGuard 
         Height          =   495
         Left            =   3720
         MaskColor       =   &H00FFFFFF&
         Picture         =   "SeguimCot.frx":335E
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Guardar los cambios"
         Top             =   360
         Width           =   615
      End
      Begin MSMask.MaskEdBox DateText1 
         Height          =   300
         Left            =   2160
         TabIndex        =   2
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
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Estado actual"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   360
         TabIndex        =   19
         Top             =   1680
         Width           =   975
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Cliente"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   360
         TabIndex        =   18
         Top             =   1080
         Width           =   480
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         Caption         =   "Nº Cotización"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   360
         TabIndex        =   17
         Top             =   240
         Width           =   960
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "/"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   1320
         TabIndex        =   16
         Top             =   480
         Width           =   105
      End
      Begin VB.Label Label3 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   2160
         TabIndex        =   15
         Top             =   240
         Width           =   450
      End
      Begin VB.Label Label23 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Versión"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   1440
         TabIndex        =   14
         Top             =   240
         Width           =   525
      End
   End
End
Attribute VB_Name = "SeguimCot"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Cotiz As Recordset
Dim CotizIt As Recordset
Private Sub Limpiar()
    Text1 = ""
    Text2 = ""
    DateText1 = Date
    Text6 = ""
    Text3 = ""
End Sub

Private Sub TraerDatos()
    If Cotiz("Fecha") <> "" Then DateText1.Text = Cotiz("Fecha")
    Traigo Me, "Clientes", "Codigo", Cotiz("IdCliente"), "Razon-Social", Text6
    Select Case Cotiz("IdStatus")
        Case "PD"
            Text3 = "PENDIENTE"
        Case "AP"
            Text3 = "ADJUDICADA PARCIALMENTE"
        Case "AT"
            Text3 = "ADJUDICADA TOTALMENTE"
        Case "NA"
            Text3 = "NO ADJUDICADA"
        Case "RP"
            Text3 = "REFERENTE PEDIDO DE PRECIOS"
    End Select
End Sub

Private Sub cmdCancel_Click()
    Limpiar
    Text1.SetFocus
End Sub


Private Sub cmdCons_Click()
    gCtz = 0
    gVer = 0
    ConsCotiz.Show 1
    If gCtz > 0 Then
        Text1 = gCtz
        Text2 = gVer
        
        Text2_KeyPress (13)
    End If

End Sub

Private Sub cmdGuard_Click()
    Cotiz.Index = "Nro+Version"
    Cotiz.Seek "=", Text1.Text, Text2.Text
    If Not Cotiz.NoMatch Then
        Cotiz.Edit
        If Option1.Value = True Then Cotiz("IdStatus") = "PD"
        If Option2.Value = True Then Cotiz("IdStatus") = "AP"
        If Option3.Value = True Then Cotiz("IdStatus") = "AT"
        If Option4.Value = True Then Cotiz("IdStatus") = "NA"
        If Option5.Value = True Then Cotiz("IdStatus") = "RP"
        Cotiz.Update
    End If
End Sub



Private Sub DateText1_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub


Private Sub Form_Load()
    Set Cotiz = DB.OpenRecordset("Cotizaciones")
    Set CotizIt = DB.OpenRecordset("Cotizaciones_Items")
    Limpiar
End Sub

Private Sub Text1_GotFocus()
    Text1.SelStart = 0
    Text1.SelLength = Len(Text1)

End Sub


Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text1 = "" Then Text1 = 0
        Cotiz.Index = "Nro"
        Cotiz.Seek "=", Text1.Text
        If Cotiz.NoMatch Then
            Text2 = 0
            Image1.Visible = True
            Text2.SetFocus
        Else
            'Traigo la última versión
            Set rVer = DB.OpenRecordset("SELECT MAX(Version) AS MaxVer FROM Cotizaciones " _
                    & "WHERE Nro_Cotizacion = " & Text1.Text)
            If rVer.RecordCount > 0 Then
                rVer.MoveFirst
                UltVer = rVer("MaxVer")
            End If
            Set rVer = Nothing
            Text2.Text = UltVer
            Text2.SetFocus
        End If

    End If

End Sub


Private Sub Text2_GotFocus()
    Text2.SelStart = 0
    Text2.SelLength = Len(Text2)

End Sub


Private Sub Text2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Text2 = "" Then Text2 = 0
        Cotiz.Index = "Nro+Version"
        Cotiz.Seek "=", Text1.Text, Text2.Text
        If Cotiz.NoMatch Then
            cmdGuard.Enabled = True
            DateText1.SetFocus
        Else
            cmdGuard.Enabled = True
            TraerDatos
            cmdCancel.SetFocus
        End If
    End If

End Sub


