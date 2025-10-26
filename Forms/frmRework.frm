VERSION 5.00
Object = "{00028CDA-0000-0000-0000-000000000046}#6.0#0"; "TDBG6.OCX"
Begin VB.Form frmRework 
   Caption         =   "ECO Rework for "
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   Begin VB.TextBox txtECODetails 
      ForeColor       =   &H80000011&
      Height          =   900
      Left            =   45
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   0
      ToolTipText     =   "Double-click here to bring up ECO"
      Top             =   2280
      Width           =   4560
   End
   Begin VB.Data datBOM 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "D:\WavePhor\DocControl\Eng.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   300
      Left            =   1800
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "bom"
      Top             =   1440
      Visible         =   0   'False
      Width           =   1140
   End
   Begin TrueDBGrid60.TDBGrid dbgrdBOM 
      Align           =   1  'Align Top
      Bindings        =   "frmRework.frx":0000
      Height          =   2055
      Left            =   0
      OleObjectBlob   =   "frmRework.frx":0015
      TabIndex        =   1
      Top             =   0
      Width           =   4680
   End
End
Attribute VB_Name = "frmRework"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public PartNumber As String
Public OK As Boolean

Public Sub PrintItem(blnPreview As Boolean)
    Dim strReportCaption As String
    
    'Get title for preview window
    strReportCaption = "Rework for " & PartNumber & " " & GetDescription(PartNumber)
    'Call report code with report name and settings
    PrintReport "ECO Rework.rpt", strReportCaption, blnPreview, False, PartNumber
End Sub

Private Sub dbgrdBOM_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    'Show current ECO's information
    txtECODetails = "ECO: " & dbgrdBOM.Columns("ECO").Text & "  DESCRIPTION: " & dbgrdBOM.Columns("Description").Text & vbCrLf & dbgrdBOM.Columns("BOMChange")
End Sub

Private Sub Form_Load()
    Dim qdfBOM As QueryDef
    Dim col As TrueDBGrid60.Column
    
    'Allow ECOMasters to edit the rework instructions
    If UserECOMaster Then
        dbgrdBOM.AllowUpdate = True
    End If
    'Lookup the rework information
    Set qdfBOM = dbEng.QueryDefs("Rework by Part Number")
    qdfBOM("Part Number") = PartNumber
    Set datBOM.Recordset = qdfBOM.OpenRecordset(dbOpenDynaset)
    'Warn user if no rework found
    If datBOM.Recordset.EOF Then
        MsgBox "No rework info available for part " & PartNumber, vbExclamation
    Else
        'Set column sizes for grid
        For Each col In dbgrdBOM.Columns
            Select Case col.Caption
            Case "ECO"
                col.Width = 600
                col.Locked = True
            Case "Date"
                col.Width = 1200
                col.Locked = True
            Case "REV"
                col.Width = 600
                col.Locked = True
            Case "Rework"
                col.Width = 5000
            Case "DescOfChange"
                col.Width = 5000
                col.Locked = True
            Case "Description"
                col.Visible = False
            Case "BOMChange", "CompleteDate", "NotComplete"
                col.Visible = False
            End Select
            col.WrapText = True
        Next
        'Set caption for BOM
        Me.Caption = Me.Caption & PartNumber & " " & GetDescription(PartNumber)
        OK = True
    End If
End Sub

Private Sub Form_Resize()
    'Don't resize if minimized
    If Me.WindowState = vbMinimized Or fMainForm.WindowState = vbMinimized Then Exit Sub
    'Don't allow form to get too small
    If Me.Height < 1500 Then Me.Height = 1500
    If Me.Width < 500 Then Me.Width = 500
    'Resize grid and move ECODetails box
    dbgrdBOM.Height = Me.Height - 1450
    txtECODetails.Width = Me.Width - 300
    txtECODetails.Top = Me.Height - 1400
End Sub

Private Sub txtECODetails_DblClick()
    'Bring up ECO
    fMainForm.OpenAnyForm "ECO", dbgrdBOM.Columns("ECO").Text 'Tell form which ECO to bring up
End Sub
