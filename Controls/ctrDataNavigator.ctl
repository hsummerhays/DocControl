VERSION 5.00
Begin VB.UserControl ctrDataNavigator 
   ClientHeight    =   315
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3720
   DefaultCancel   =   -1  'True
   ScaleHeight     =   315
   ScaleWidth      =   3720
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   315
      Left            =   3000
      TabIndex        =   4
      Top             =   0
      Width           =   690
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "Edit"
      Height          =   315
      Left            =   750
      TabIndex        =   1
      Top             =   0
      Width           =   690
   End
   Begin VB.CommandButton cmdFind 
      Caption         =   "Find"
      Height          =   315
      Left            =   2250
      TabIndex        =   3
      Top             =   0
      Width           =   690
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "Delete"
      Height          =   315
      Left            =   1500
      TabIndex        =   2
      Top             =   0
      Width           =   690
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "Add"
      Height          =   315
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   690
   End
End
Attribute VB_Name = "ctrDataNavigator"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public DataControl As Data  'Stores refrence to parent form's main data control
Private LinkField As String  'Stores name of field linked to child recordsets
Private LinkField2 As String
Public LinkControl As Variant   'Stores reference to control bound to LinkedField
Public LinkControl2 As Variant
Public SearchField As String    'Stores name of field to search on
Public BoundControls As New Collection  'Stores references to all controls bound to DataControl
Public DataChildren As New DataControlChildren  'Stores information about child recordsets
Public EditMode As Boolean  'Tracks current mode - Edit or not
Public NewRecord As Boolean 'Tracks if record is new or existing
Public ControlsCurrent As Boolean   'True if no data has been modified
Public ParentForm As Form   'Stores reference to parent form
Public DataChanged As Boolean
Public CheckDataChanged As Boolean
Private OrigData() As Variant
Public Transactional As Boolean
Public DataSpace As Workspace
Public SingleFind As Boolean    'Make so find function always uses findfirst

Public Sub cmdAdd_Click()
    Dim bValidData As Boolean
    
    If EditMode Then    'Save Button
        'Save changes
        'Not ready to unload form
        ControlsCurrent = False
        
        'Check to see if data is valid
        If CheckData Then   'Generic checking went OK
            'Data is valid
            bValidData = True
            'Call Parent's validation if exists
            On Error Resume Next
            bValidData = ParentForm.DataNavValidate
            On Error GoTo 0
        End If
        If bValidData Then
            'Update Record
            On Error GoTo ErrHandler
            DataControl.UpdateRecord
            On Error GoTo 0
            If NewRecord Then
                DataControl.Recordset.Bookmark = DataControl.Recordset.LastModified
            End If
        Else
            'Exit if Record could not be updated
            On Error Resume Next
            ParentForm.ErrorOnSave
            On Error GoTo 0
            Exit Sub
        End If
        If Transactional Then
            DataSpace.CommitTrans
        End If
        'Disable fields and reconfigure buttons
        SetEditMode False
        DataReposition  'Refresh DataControl caption & children
        'Ready to unload form
        ControlsCurrent = True
        On Error Resume Next
        ParentForm.DataNavSave
        On Error GoTo 0
        'Commit transaction if needed
    Else                'Add Button
        'Add New
        'Begin transaction if needed
        If Transactional Then
            DataSpace.BeginTrans
        End If
        'Set Flag
        NewRecord = True
        'Add new record to cache
        DataControl.Recordset.AddNew
        'Call Parent's AddNew if exists
        On Error Resume Next
        ParentForm.DataNavAddNew
        On Error GoTo 0
        'Enable fields and reconfigure buttons
        SetEditMode True
        DataControl.Caption = "New Record"
        'Set focus to LinkField
        If IsObject(LinkControl) Then
            If LinkControl.Visible And LinkControl.Enabled Then
                LinkControl.SetFocus
            End If
        End If
        'Reset DataChanged flag - Always true when adding.
        DataChanged = True
    End If
    Exit Sub
    
ErrHandler:
    MsgBox Err.Number & " " & Err.Description
    If NewRecord Then
        'New Records act funny when error occurs - notify user and cancel
        MsgBox "Add new record cancelled."
        'Rollback transaction if needed
        If Transactional Then
            DataSpace.Rollback
        Else
            cmdDelete_Click
        End If
    End If
    Exit Sub
End Sub

Public Sub cmdClose_Click()
    Unload ParentForm
End Sub

Public Sub cmdDelete_Click()
    Dim bValidData As Boolean
    If EditMode Then            'Cancel Button
        'Cancel changes
        If NewRecord Then
            'Move to next or last record
            DataControl.Recordset.CancelUpdate
        Else
            'Revert - UpdateControls
            DataControl.UpdateControls
        End If
        'Rollback transaction if needed
        If Transactional Then
            DataSpace.Rollback
        End If
        SetEditMode False
        DataReposition  'Refresh DataControl caption & children
        'Ready to unload form
        ControlsCurrent = True
        On Error Resume Next
        ParentForm.DataNavCancel
        On Error GoTo 0
    Else                        'Delete Button
        'Delete and move
        With DataControl.Recordset
            bValidData = True
           'Call Parent's validation if exists
            On Error Resume Next
            bValidData = ParentForm.DataNavDelete
            On Error GoTo 0
            If bValidData Then
                If MsgBox("Are you sure you want to" _
                    & " delete current record?", vbYesNo) _
                    = vbYes Then
                    .Delete
                    MoveForward
                End If
            End If
        End With
        CheckNoRecords
    End If
End Sub

Public Sub cmdEdit_Click()
    If RecordDeleted(DataControl.Recordset) Then
        MsgBox "Sorry, record has been deleted"
        DataReposition
        Exit Sub
    End If
    SetEditMode True
    On Error Resume Next
    ParentForm.DataNavEdit
    On Error GoTo 0
    'Reset DataChanged flag
    DataChanged = False
    'Commit transaction if needed
    If Transactional Then
        DataSpace.BeginTrans
    End If
End Sub

Public Sub cmdFind_Click()
    Dim sSearch As String
    Dim vLastRecord As Variant
    Dim sSQL As String
    Static sLastSearch As String
    
    With DataControl.Recordset
        sSearch = InputBox("Enter " & SearchField & " to search for?", "Find", sLastSearch)
        If Not sSearch = "" Then    'Exit if user press cancel
            vLastRecord = DataControl.Recordset.Bookmark
            'Look for wildcards - if found, use Like
            If InStr(sSearch, "*") > 0 Or InStr(sSearch, "?") > 0 Then
                sSQL = SearchField & " Like '" & sSearch & "'"
            Else
                If DataControl.Recordset.Fields(SearchField).Type = dbLong Then
                    sSQL = SearchField & " = " & sSearch
                Else
                    sSQL = SearchField & " = '" & sSearch & "'"
                End If
            End If
            If Not sSearch = sLastSearch Or SingleFind Then   'New search
                .FindFirst sSQL
            Else                    'Same as last search
                .FindNext sSQL
            End If
            If .NoMatch Then
                sLastSearch = ""
                MsgBox "No matching records found"
                DataControl.Recordset.Bookmark = vLastRecord
            Else    'Found so allow to keep looking further
                sLastSearch = sSearch
            End If
        End If
    End With
End Sub

Public Sub SetCaption(sCaption As String)
    'Allow external procedure to set DataControl caption
    DataControl.Caption = sCaption
End Sub

Public Sub EnableControls(bEnable As Boolean, colControls As Collection)
    Dim vControl As Variant
    Dim vFirstControl As Variant

    'This procedure will enable or disable all controls in a collection
    For Each vControl In colControls
        'If vControl.Enabled = bEnable Then Exit Sub
        If TypeOf vControl Is TextBox Then
            vControl.Locked = Not bEnable
            If bEnable Then
                vControl.ForeColor = vbBlack
            Else
                vControl.ForeColor = vbGrayText
            End If
        Else
            vControl.Enabled = bEnable
        End If
        'Only get FirstControl if enabling it
        If bEnable And Not IsObject(vFirstControl) Then
            Set vFirstControl = vControl
        End If
    Next
        
    'Set focus and select FirstControl
    If IsObject(vFirstControl) Then
        vFirstControl.SetFocus
        If TypeOf vFirstControl Is TextBox Then
            vFirstControl.SelStart = 0
            vFirstControl.SelLength = Len(vFirstControl.Text)
        End If
    End If
End Sub

Public Sub AddBoundControls(colCollection As Collection, ParamArray vControls())
    Dim iUpper As Integer
    Dim i As Integer
    
    'This code will work as long as there are at least two vControls
    'It allows programmer to send a collection object along with an array
    'of controls to be added to the collection object.  It adds the
    'controls to the collection
    iUpper = UBound(vControls)
    For i = LBound(vControls) To iUpper
        colCollection.Add vControls(i)
    Next
End Sub

Private Sub UserControl_Initialize()
    'Give access to the data control
    'Set DataControl = datDataControl
End Sub

Public Sub DataReposition()
    Dim CurLinkValue As String
    Dim LinkValue As String
    Dim LinkValue2 As String
    Dim vChild As DataControlInfo
    Dim sSQL As String
    Dim bIsNum As Boolean
    Dim lNextRecord As Long
    Static bRequery As Boolean
    Dim qdfTemp As QueryDef
    
    If bRequery Then Exit Sub   'Exit if requerying
    
    With DataControl
        'If current record is deleted, then requery
        If RecordDeleted(.Recordset) Then
            'Skip over deleted record and requery
            With .Recordset
                lNextRecord = .AbsolutePosition
                bRequery = True
                .Requery
                .MoveLast
                On Error Resume Next
                .AbsolutePosition = lNextRecord
            End With
            On Error GoTo 0
            bRequery = False
        End If
    
        'Show record position
        If .Recordset.EOF Then
            .Caption = "No Records"
        Else
            'Display current record number
            .Caption = "Record: " & .Recordset.AbsolutePosition + 1 _
                & " of " & .Recordset.RecordCount
        End If
        
        If LinkField = "" Then GoTo Repositioned 'Link field is empty - assume no children
        
        If CheckNoRecords Or .Recordset.EOF Then
            'If no records - children need to be cleared
            LinkValue = ""
        Else
            'We moved to a new record - Set LinkValue
            LinkValue = .Recordset.Fields(LinkField)
            On Error Resume Next
            LinkValue2 = .Recordset.Fields(LinkField2)
            On Error GoTo 0
            bIsNum = .Recordset.Fields(LinkField).Type = dbLong
        End If
    End With
    
    'Select child records
    For Each vChild In DataChildren
        With vChild
            If .iLinkNumber = 2 Then
                CurLinkValue = LinkValue2
            Else
                CurLinkValue = LinkValue
            End If
            'Populate RecordSet according to type
            If TypeOf .RecordSource Is QueryDef Then
                Set qdfTemp = .RecordSource
                qdfTemp(.LinkField) = CurLinkValue
                Set .DataControl.Recordset = qdfTemp.OpenRecordset(.lRSType)
            Else
                sSQL = ""
                If .SQLBeforeKey = "" Then
                    sSQL = "Select * From " & .RecordSource
                Else
                    sSQL = .SQLBeforeKey
                End If
                If bIsNum Then
                    sSQL = sSQL & " Where " & .LinkField & " = " & CurLinkValue & " " & .SQLAfterKey
                Else
                    sSQL = sSQL & " Where " & .LinkField & " = '" & CurLinkValue & "' " & .SQLAfterKey
                End If
                Set .DataControl.Recordset = dbMfg.OpenRecordset(sSQL, .lRSType)
            End If
            'Enable Childs BoundControls
            EnableControls .DataControl.Recordset.RecordCount, vChild.Controls
        End With
    Next
Repositioned:
    'Run parent AfterReposition
    On Error Resume Next
    ParentForm.DataNavAfterRepos
    On Error GoTo 0
End Sub

Public Sub DataError(DataErr As Integer, Response As Integer)
  'This is where you would put error handling code
  'If you want to ignore errors, comment out the next line
  'If you want to trap them, add code here to handle them
  MsgBox "Data error event hit err:" & Error$(DataErr)
  Response = 0  'Throw away the error
End Sub

Private Sub SetEditMode(bEditMode As Boolean)
    Dim x As Integer
    Dim vControl As Variant
    EditMode = bEditMode
    'Get data or compare data when switching to editmode
    If CheckDataChanged And EditMode Then
        For Each vControl In BoundControls
            x = x + 1
            'Get and store data values
            OrigData(x) = vControl.Text
        Next
    End If
    'Disable data control & find button when editing
    DataControl.Enabled = Not EditMode
    cmdFind.Enabled = Not EditMode
    'Enable/Disable Link Field if NewRecord
    If NewRecord And IsObject(LinkControl) Then
        LinkControl.Enabled = EditMode
    End If
    If EditMode Then
        'Enable bound bontrols
        EnableControls True, BoundControls
        'Setup save and cancel buttons
        cmdAdd.Caption = "Save"
        cmdAdd.Default = True
        cmdDelete.Caption = "Cancel"
        cmdDelete.Enabled = True
        'Disable Edit Button
        cmdEdit.Enabled = False
    Else
        'Disable all fields
        EnableControls False, BoundControls
        'Enable buttons as needed
        CheckNoRecords
        'Set button captions
        cmdAdd.Caption = "Add"
        cmdAdd.Default = False
        cmdDelete.Caption = "Delete"
        'cmdClose.Cancel = True
        'Clear NewRecord flag
        NewRecord = False
    End If
End Sub

Private Sub MoveForward()
    'Move to next record but not to end of file
    With DataControl.Recordset
        If Not .EOF Then .MoveNext
        If .EOF And Not .RecordCount = 0 Then .MoveLast
    End With
End Sub

Private Function CheckNoRecords()
    Dim bRecordsExist As Boolean
    
    'If there are records to edit then enable Edit and Delete
    bRecordsExist = DataControl.Recordset.RecordCount
    cmdEdit.Enabled = bRecordsExist And Not EditMode
    cmdDelete.Enabled = bRecordsExist
    cmdFind.Enabled = bRecordsExist And Not EditMode
    DataControl.Enabled = bRecordsExist And Not EditMode
    CheckNoRecords = Not bRecordsExist
End Function

Public Sub Setup()
    'What needs to be setup?
    'Referencing Parent gives an error during unload - make own reference
    Set ParentForm = Parent
    'Get LinkField name if there is one
    If IsObject(LinkControl) Then
        LinkField = LinkControl.DataField
    End If
    If IsObject(LinkControl2) Then
        LinkField2 = LinkControl2.DataField
    End If
    'Setup buttons according to if Records or NoRecords
    SetEditMode False
    'DataReposition
    If Not DataControl.Recordset.EOF Then
        DataControl.Recordset.MoveLast
        DataControl.Recordset.MoveFirst
    Else
        DataReposition
    End If
    'Size array to track values stored in controls
    ReDim OrigData(BoundControls.Count)
End Sub

Public Function DataUnload() As Boolean
    Dim x As Integer
    Dim vControl As Variant
    Dim iChoice
    'If edit mode - ask user if save or cancel
    If EditMode Then
        'Compare data to see if it changed
        If CheckDataChanged Then
            For Each vControl In BoundControls
                x = x + 1
                'Compare data values
                If OrigData(x) <> vControl.Text Then
                    DataChanged = True
                    Exit For
                End If
            Next
        End If
        ControlsCurrent = False
        ParentForm.SetFocus
        If (CheckDataChanged And DataChanged) Or Not CheckDataChanged Then
            iChoice = MsgBox("Save changes?", vbYesNoCancel, "Exit")
        Else
            'Nothing changed so just hit cancel and exit
            iChoice = vbNo
        End If
        Select Case iChoice
        Case vbYes
            cmdAdd_Click    'hits save button
        Case vbNo
            cmdDelete_Click 'hits cancel button
        End Select
        DataUnload = ControlsCurrent
    Else
        DataUnload = True
    End If
End Function

Public Sub CheckDataAction(Action As Integer, Save As Integer)
    'This subroutine allows programmer to cancel a Validation
    If Action = vbDataActionUnload Then
        If Not DataUnload Then
            'Cancel if tried to unload, but user pressed cancel
            Action = 0
            Save = 0    'If save is not 0 action will be ignored
        End If
    End If
End Sub

Public Function CheckData() As Boolean
    Dim vControl As Variant
    Dim sMessage As String
    
    'Check LinkControl
    If NewRecord And IsObject(LinkControl) Then
        'Check for errors
        sMessage = CheckLinkControl
        'Set LinkControl as current (for setfocus)
        Set vControl = LinkControl
    End If
    
    'Check Other Controls
    If sMessage = "" Then   'No errors yet
        'Check each bound control for valid size and type
        For Each vControl In BoundControls
            sMessage = CheckTypeAndLen(vControl)
            If Not sMessage = "" Then Exit For
        Next
    End If
    
    If Not sMessage = "" Then   'Error occured
        'Show message
        MsgBox sMessage
        'Set focus on the control with the problem
        vControl.SetFocus
    Else
        'All controls have valid data
        CheckData = True
    End If
    
End Function

Private Function CheckLinkControl() As String
    Dim vData As Variant
    Dim sFind As String
    Dim fldField As Field
    Dim rstTemp As Recordset
    Dim sMessage As String
    
    'Make sure LinkControl contains valid type and len
    sMessage = CheckTypeAndLen(LinkControl)
    
    If sMessage = "" Then   'Valid type and len
        'Get field from Control
        Set fldField = GetControlField(LinkControl)
        'Get Data from field
        vData = LinkControl.Text
        'Check for empty string
        If fldField.Type = dbText And vData = "" Then
            sMessage = "Part number cannot remain empty"
        End If
    End If
    
    'Check for non duplicated field
    If sMessage = "" Then
        'Clone recordset so we don't move the pointer
        Set rstTemp = DataControl.Recordset.Clone
        'Check for numeric field
        If fldField.Type = dbText Then
            sFind = " '" & vData & "'"
        Else
            sFind = vData
        End If
        'Look for duplicates
        rstTemp.FindFirst LinkField & " = " & sFind
        'Duplicate found?
        If Not rstTemp.NoMatch Then
            sMessage = "Duplicate " & LinkField
        End If
    End If
    
    CheckLinkControl = sMessage
End Function

Private Function CheckTypeAndLen(vControl As Variant) As String
    Dim fldField As Variant
    Dim vData As Variant
    Dim vDiscard As Variant
    Dim bInvalid As Boolean
    Dim sMessage As String
    Dim sFieldName As String
    Dim iFieldSize As Integer
    Dim iTextSize As Integer
    
    'Ignore Combo and list boxes
    If TypeOf vControl Is DBCombo Or TypeOf vControl Is _
        ComboBox Or TypeOf vControl Is ListBox Then Exit _
        Function
    'Get field information
    On Error Resume Next
    Set fldField = GetControlField(vControl)
    'Exit function if no field returned (control was not bound)
    If Not TypeOf fldField Is Field Then Exit Function
    sFieldName = fldField.Name
    iFieldSize = fldField.Size
    vData = vControl.Text
    iTextSize = Len(vData)
        
    On Error GoTo InvalidData
    Select Case fldField.Type
    Case dbText
        vDiscard = CStr(vData)
        If bInvalid Then
            sMessage = "Invalid text entered for " & sFieldName
        ElseIf iTextSize > iFieldSize Then
            sMessage = sFieldName & " must be shorter" & _
                vbCrLf & "than " & iFieldSize + 1 & " characters"
        End If
    Case dbInteger
        vDiscard = CInt(vData)
        If bInvalid Then
            sMessage = "Please enter an integer" & _
             vbCrLf & "between -32,768 and 32,767"
        End If
    Case dbDate
        vDiscard = CDate(vData)
        If bInvalid Then
            sMessage = "Enter a valid date"
        End If
    Case dbLong
        vDiscard = CLng(vData)
        If bInvalid Then
            sMessage = "Please enter an integer" & _
             vbCrLf & "between -2,147,483,648 and 2,147,483,647"
        End If
    Case dbSingle
        vDiscard = CSng(vData)
        If bInvalid Then
            sMessage = "Value out of range"
        End If
    Case dbDouble
        vDiscard = CDbl(vData)
        If bInvalid Then
            sMessage = "Value out of range"
        End If
    Case Else
        'Assume valid
    End Select
    On Error GoTo 0
    
    'Return message
    CheckTypeAndLen = sMessage
    Exit Function
    
InvalidData:
    bInvalid = True
    Resume Next
End Function

Private Function GetControlField(vControl As Variant) As Object
    On Error Resume Next
    Set GetControlField = DataControl.Recordset.Fields(vControl.DataField)
End Function

Public Function RecordDeleted(rstTemp As Recordset) As Boolean
    Dim vTemp As Variant
    If rstTemp.EOF Then Exit Function
    
    'A deleted record will give an error when referencing a field
    On Error GoTo DelError
    vTemp = rstTemp.Fields(0)
    Exit Function

DelError:
    RecordDeleted = True
End Function
