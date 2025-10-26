VERSION 5.00
Object = "{00028CDA-0000-0000-0000-000000000046}#6.0#0"; "TDBG6.OCX"
Begin VB.Form frmManage 
   Caption         =   "Manage Tables"
   ClientHeight    =   4110
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6195
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   4110
   ScaleWidth      =   6195
   Begin VB.Data datManage 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   300
      Left            =   2520
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   1935
      Visible         =   0   'False
      Width           =   1155
   End
   Begin TrueDBGrid60.TDBGrid dbgrdManage 
      Align           =   1  'Align Top
      Bindings        =   "frmManage.frx":0000
      Height          =   3795
      Left            =   0
      OleObjectBlob   =   "frmManage.frx":0018
      TabIndex        =   0
      Top             =   0
      Width           =   6195
   End
End
Attribute VB_Name = "frmManage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public mstrFormCaption As String
Public mstrQueryName As String
Public mstrMainField As String
Public mobjColumnAttributes As New ColumnAttributesCollection
Public mstrMainOrigValue As String
Public mblnNoUpdate As Boolean
Public mintRowHeight As Integer
Public strParam1Name, strParam1Value As String
Public strParam2Name, strParam2Value As String
Public OK As Boolean

Public Sub PrintItem(blnPreview As Boolean)
    Dim strReportCaption As String
    Dim strReportName As String
    Dim blnUseRecordset As Boolean
    
    'Report only for certain queries
    Select Case mstrQueryName
    Case "IncompleteECOs"
        strReportName = "IncompleteECOs.rpt"
        strReportCaption = "Incomplete ECO List"
    Case "BOM Compare"
        strReportName = "BOMCompare.rpt"
        strReportCaption = Me.Caption
    Case "QPL Manufacturers"
        strReportName = "QPL.rpt"
        strReportCaption = Me.Caption
    Case "DocRevUsage"
        strReportName = "DRU.rpt"
        strReportCaption = Me.Caption
        blnUseRecordset = True
    Case Else
        MsgBox "No report for this list", vbExclamation
        Exit Sub
    End Select
    
    'Call PrintReport code with report name and settings
    If blnUseRecordset Then
        PrintReport strReportName, strReportCaption, blnPreview, False, datManage.Recordset
    ElseIf strParam1Name = "" Then
        PrintReport strReportName, strReportCaption, blnPreview, False
    ElseIf strParam2Name = "" Then
        PrintReport strReportName, strReportCaption, blnPreview, False, strParam1Value
    Else
        PrintReport strReportName, strReportCaption, blnPreview, False, strParam1Value, strParam2Value
    End If
End Sub

Private Sub dbgrdManage_DblClick()
    If dbgrdManage.Columns(dbgrdManage.col).Caption = "ECO" Then
        fMainForm.OpenAnyForm "ECO", dbgrdManage.Columns(dbgrdManage.col).Value
    End If
End Sub

Private Sub Form_Load()
    Dim qdfTemp As QueryDef
    Dim objColumn As ColumnAttributes
    Dim colColumn As Column
    Dim x As Integer
    
    'get data for grid
    Set qdfTemp = dbEng.QueryDefs(mstrQueryName)
    If strParam1Name <> "" Then
        qdfTemp(strParam1Name) = strParam1Value
    End If
    If strParam2Name <> "" Then
        qdfTemp(strParam2Name) = strParam2Value
    End If
    Set datManage.Recordset = qdfTemp.OpenRecordset()
    'Set column sizes for grid
    For Each objColumn In mobjColumnAttributes
        With dbgrdManage.Columns(objColumn.Name)
            If objColumn.Width = 0 Then
                .Visible = False
            Else
                .Width = objColumn.Width
                .WrapText = objColumn.WrapText
            End If
        End With
    Next
    'Show boolean values as check boxes
    For Each colColumn In dbgrdManage.Columns
        If datManage.Recordset.Fields(colColumn.Caption).Type = dbBoolean Then
            colColumn.ValueItems.Presentation = dbgCheckBox
        End If
        If colColumn.Caption = "ECO" Then
            dbgrdManage.ToolTipText = "Double click ECO number to view ECO"
        End If
    Next
    'Set whether grid is updateable
    dbgrdManage.AllowAddNew = Not mblnNoUpdate
    dbgrdManage.AllowUpdate = Not mblnNoUpdate
    'Set row height
    If mintRowHeight <> 0 Then
        dbgrdManage.RowHeight = mintRowHeight
    End If
    
    'Set caption for form
    Me.Caption = mstrFormCaption
    OK = True
End Sub

Private Sub Form_Resize()
    If Me.WindowState = vbMinimized Or fMainForm.WindowState = vbMinimized Then Exit Sub
    dbgrdManage.Height = Me.Height - 400
End Sub

Private Sub dbgrdManage_AfterColEdit(ByVal ColIndex As Integer)
    'If they edited the main field - warn them
    If dbgrdManage.Columns(ColIndex).Caption = mstrMainField _
        And dbgrdManage.AddNewMode <> dbgAddNewPending And _
        Trim(dbgrdManage.Columns(ColIndex).Text) <> _
        Trim(mstrMainOrigValue) Then
        If MsgBox("Are you sure you want to change " _
            & mstrMainField & " from '" & Trim(mstrMainOrigValue) _
            & "' to '" & Trim(dbgrdManage.Columns(ColIndex).Text) _
            & "'?  Doing so will affect every ECO that " _
            & "references this " & mstrMainField, _
            vbQuestion + vbOKCancel + vbDefaultButton2, _
            "Change " & mstrMainField) = vbCancel Then
            dbgrdManage.Columns(ColIndex).Text = mstrMainOrigValue
        End If
    End If
    dbgrdManage.SetFocus
End Sub

Private Sub dbgrdManage_BeforeColEdit(ByVal ColIndex As Integer, ByVal KeyAscii As Integer, Cancel As Integer)
    If dbgrdManage.Columns(ColIndex).Caption = mstrMainField Then
        mstrMainOrigValue = dbgrdManage.Columns(ColIndex).Text
    End If
End Sub

Private Sub dbgrdManage_BeforeDelete(Cancel As Integer)
    'Don't allow deletion - tell user why
    MsgBox "Deletion not allow.  Mark inactive instead.", vbExclamation, "Delete"
    Cancel = 1
    'Set focus back to grid when done prompting user so user can press delete again if nescessary
    dbgrdManage.SetFocus
End Sub

Private Sub dbgrdManage_BeforeUpdate(Cancel As Integer)
    If dbgrdManage.AddNewMode = dbgAddNewPending Then
        'New record being added - validate
        'MainField cannot be empty
        If dbgrdManage.Columns(mstrMainField).Text = "" Then
            MsgBox mstrMainField & " cannot remain empty.", vbExclamation, "Update Record"
            Cancel = 1
        End If
    End If
End Sub

Private Sub dbgrdManage_Error(ByVal DataError As Integer, Response As Integer)
    'Handle errors
    If DataError = 16389 Then   'Action was cancelled by code
        Response = 0
    End If
End Sub

Private Sub dbgrdManage_LostFocus()
    If dbgrdManage.AllowUpdate Then
        'Force current row to update
        On Error GoTo UpdateErr
        dbgrdManage.Update
        On Error GoTo 0
    End If
    Exit Sub
UpdateErr:
    MsgBox Err.Number & " " & Err.Description, vbExclamation
End Sub

Private Sub dbgrdManage_SelChange(Cancel As Integer)
    'Make sure the selected row can be deleted by pressing del key.
    dbgrdManage.SetFocus
End Sub
