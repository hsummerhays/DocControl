VERSION 5.00
Object = "{00028CDA-0000-0000-0000-000000000046}#6.0#0"; "tdbg6.ocx"
Begin VB.Form frmBOM 
   Caption         =   "BOM for "
   ClientHeight    =   3150
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   3150
   ScaleWidth      =   4680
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
      Bindings        =   "frmBOM.frx":0000
      Height          =   2655
      Left            =   0
      OleObjectBlob   =   "frmBOM.frx":0015
      TabIndex        =   0
      Top             =   0
      Width           =   4680
   End
End
Attribute VB_Name = "frmBOM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public PartNumber As String
Public OK As Boolean

Public Sub PrintItem(blnPreview As Boolean)
    Dim strReportCaption As String
    
    'Set the caption for the preview screen
    strReportCaption = "BOM for " & PartNumber & " " & GetPartDesc(PartNumber)
    'Call PrintReport code with report name and settings
    PrintReport "BOM.rpt", strReportCaption, blnPreview, False, PartNumber
End Sub

Private Sub dbgrdBOM_DblClick()
    Dim col As Column, strNumber As String
    Set col = dbgrdBOM.Columns(dbgrdBOM.col)
    Dim frmTemp As Form
    If col.Caption = "Part#" Then
        strNumber = col.Value
        'Show QPL info
        Set frmTemp = New frmManage
        With frmTemp
            .mstrFormCaption = "QPL Info for " & strNumber & " " & GetQPLDesc(strNumber)
            .mstrQueryName = "QPL Manufacturers"
            .mobjColumnAttributes.Add "Manufacturer", 3000, False
            .mobjColumnAttributes.Add "Mfrs Part#", 3000, False
            .mobjColumnAttributes.Add "QPL ID", 1200, False
            .mblnNoUpdate = True
            .strParam1Name = "Part Number"
            .strParam1Value = strNumber
        End With
        frmTemp.Show
    End If
End Sub

Private Sub Form_Load()
    Dim qdfBOM As QueryDef
    Dim col As Column
    
    'Retrieve the BOM from the database
    Set qdfBOM = dbEng.QueryDefs("BOM With Descriptions")
    qdfBOM("Part Number") = PartNumber
    Set datBOM.Recordset = qdfBOM.OpenRecordset(dbOpenSnapshot)
    If datBOM.Recordset.EOF Then
        MsgBox "No BOM for part " & PartNumber, vbExclamation
    Else
        'Set column settings for grid
        dbgrdBOM.ToolTipText = "Double click Part# to view QPL info"
        For Each col In dbgrdBOM.Columns
            Select Case col.Caption
            Case "Part#"
                col.Width = 800
            Case "Qty"
                col.Width = 800
                col.NumberFormat = "Fixed"
            Case "Description"
                col.Width = 5000
            Case "Cost"
                col.Width = 1000
                col.NumberFormat = "$0.000"
            Case "UOM"
                col.Width = 500
            End Select
        Next
        'Set caption for BOM
        Me.Caption = Me.Caption & PartNumber & " " & GetPartDesc(PartNumber)
        OK = True
    End If
End Sub

Private Sub Form_Resize()
    'Don't resize if minimized
    If Me.WindowState = vbMinimized Or fMainForm.WindowState = vbMinimized Then Exit Sub
    'Resize the grid to fit the form
    dbgrdBOM.Height = Me.Height - 400
End Sub
