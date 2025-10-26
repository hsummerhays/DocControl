VERSION 5.00
Object = "{00028CDA-0000-0000-0000-000000000046}#6.0#0"; "TDBG6.OCX"
Begin VB.Form frmRevControl 
   Caption         =   "Revision List"
   ClientHeight    =   2970
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7260
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   2970
   ScaleWidth      =   7260
   Begin VB.Data datRevisions 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "D:\WavePhor\VBECO\ENG.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   240
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "RevisionControlTemplate"
      Top             =   2280
      Visible         =   0   'False
      Width           =   2490
   End
   Begin VB.TextBox txtPart 
      Height          =   315
      Index           =   4
      Left            =   5640
      TabIndex        =   4
      Top             =   360
      Width           =   1215
   End
   Begin VB.TextBox txtPart 
      Height          =   315
      Index           =   3
      Left            =   4320
      TabIndex        =   3
      Top             =   360
      Width           =   1215
   End
   Begin VB.TextBox txtPart 
      Height          =   315
      Index           =   2
      Left            =   3000
      TabIndex        =   2
      Top             =   360
      Width           =   1215
   End
   Begin VB.TextBox txtPart 
      Height          =   315
      Index           =   1
      Left            =   1680
      TabIndex        =   1
      Top             =   360
      Width           =   1215
   End
   Begin VB.CommandButton cmdReport 
      Caption         =   "Report"
      Height          =   390
      Left            =   3960
      TabIndex        =   5
      Top             =   2280
      Visible         =   0   'False
      Width           =   990
   End
   Begin VB.TextBox txtPart 
      Height          =   315
      Index           =   0
      Left            =   360
      TabIndex        =   0
      Top             =   360
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Caption         =   "Part Numbers"
      Height          =   735
      Left            =   120
      TabIndex        =   6
      Top             =   120
      Width           =   6975
   End
   Begin TrueDBGrid60.TDBGrid dbgrdRevisions 
      Align           =   2  'Align Bottom
      Bindings        =   "frmRevControl.frx":0000
      Height          =   1935
      Left            =   0
      OleObjectBlob   =   "frmRevControl.frx":001B
      TabIndex        =   7
      Top             =   1035
      Width           =   7260
   End
End
Attribute VB_Name = "frmRevControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim FormTitle As String

Private Sub dbgrdRevisions_HeadClick(ByVal ColIndex As Integer)
    'Don't open form if header clicked was not an ECO number
    If Val(dbgrdRevisions.Columns(ColIndex).Caption) > 0 Then
        'Open ECO form with current ECO number
        fMainForm.OpenAnyForm "ECO", dbgrdRevisions.Columns(ColIndex).Caption
    End If
End Sub

Private Sub Form_Load()
    Dim qdfTemp As QueryDef
    
    'Remember original form caption
    FormTitle = Me.Caption
    'Populate grid with empty list
    Set qdfTemp = dbEng.QueryDefs("Revision Tracking")
    qdfTemp("Part Number") = ""
    Set datRevisions.Recordset = qdfTemp.OpenRecordset(dbOpenSnapshot)
End Sub

Private Sub Form_Resize()
    Const MinHeight = 3375
    'Don't resize if minimized
    If Me.WindowState = vbMinimized Or fMainForm.WindowState = vbMinimized Then Exit Sub
    'Don't allow form to get too small
    If Me.Height < MinHeight Then
        Me.Height = MinHeight
    End If
    'Resize grid
    dbgrdRevisions.Height = Me.Height - 1005 - 405
End Sub

Private Sub txtPart_Change(Index As Integer)
    Dim x As Integer
    Dim qdfTemp As QueryDef
    Dim rstTemp As Recordset
    Dim col As Column
    
    'Update the form title
    Me.Caption = FormTitle & " - "
    For x = 0 To 4
        Me.Caption = Me.Caption + txtPart.Item(x) & " "
    Next
    
    'Lookup list of ECO's that match
    Set qdfTemp = dbEng.QueryDefs("Revision Tracking 5")
    qdfTemp("Part Number") = txtPart.Item(0)
    qdfTemp("Part Number1") = txtPart.Item(1)
    qdfTemp("Part Number2") = txtPart.Item(2)
    qdfTemp("Part Number3") = txtPart.Item(3)
    qdfTemp("Part Number4") = txtPart.Item(4)
    Set datRevisions.Recordset = qdfTemp.OpenRecordset(dbOpenSnapshot)
    'Resize the columns to make them look good
    For Each col In dbgrdRevisions.Columns
        Select Case col.Caption
        Case "Description"
            col.Width = 2800
        Case "Type"
            col.Width = 1700
        Case "Part"
            col.Width = 600
        Case Else
            col.Width = 450
        End Select
    Next
End Sub
