VERSION 5.00
Object = "{FAEEE763-117E-101B-8933-08002B2F4F5A}#1.1#0"; "DBLIST32.OCX"
Object = "{00028CDA-0000-0000-0000-000000000046}#6.0#0"; "TDBG6.OCX"
Begin VB.Form frmECO 
   Caption         =   "ECO"
   ClientHeight    =   4950
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8205
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   4950
   ScaleWidth      =   8205
   Begin DocControl.ctrDataNavigator ctrDataNav 
      Height          =   315
      Left            =   1110
      TabIndex        =   25
      Top             =   4335
      Visible         =   0   'False
      Width           =   3720
      _ExtentX        =   6562
      _ExtentY        =   556
   End
   Begin VB.CheckBox chkVoid 
      DataField       =   "Void"
      DataSource      =   "datECO"
      Height          =   495
      Left            =   285
      TabIndex        =   24
      Top             =   1725
      Visible         =   0   'False
      Width           =   390
   End
   Begin VB.TextBox txtCompleteUser 
      DataField       =   "CompleteUser"
      DataSource      =   "datECO"
      Height          =   300
      Left            =   180
      TabIndex        =   23
      Top             =   1215
      Visible         =   0   'False
      Width           =   705
   End
   Begin VB.TextBox txtCompleteDate 
      DataField       =   "CompleteDate"
      DataSource      =   "datECO"
      Height          =   300
      Left            =   150
      TabIndex        =   22
      Top             =   1485
      Visible         =   0   'False
      Width           =   630
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   495
      Left            =   2865
      TabIndex        =   10
      Top             =   4320
      Visible         =   0   'False
      Width           =   1185
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   495
      Left            =   6660
      TabIndex        =   13
      Top             =   4320
      Width           =   1185
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "Edit"
      Height          =   495
      Left            =   1590
      TabIndex        =   9
      Top             =   4320
      Width           =   1185
   End
   Begin VB.CommandButton cmdComplete 
      Caption         =   "Mark Complete"
      Enabled         =   0   'False
      Height          =   495
      Left            =   4125
      TabIndex        =   11
      Top             =   4320
      Width           =   1185
   End
   Begin VB.CommandButton cmdVoid 
      Caption         =   "Mark Void"
      Enabled         =   0   'False
      Height          =   495
      Left            =   2865
      TabIndex        =   21
      Top             =   4320
      Width           =   1185
   End
   Begin VB.CommandButton cmdJump 
      Caption         =   "Jump To ECO"
      Height          =   495
      Left            =   5400
      TabIndex        =   12
      Top             =   4320
      Width           =   1185
   End
   Begin VB.CommandButton cmdCreate 
      Caption         =   "Create New"
      Enabled         =   0   'False
      Height          =   495
      Left            =   330
      TabIndex        =   8
      Top             =   4320
      Width           =   1185
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   3405
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "Active Users"
      Top             =   1560
      Visible         =   0   'False
      Width           =   1155
   End
   Begin MSDBCtls.DBCombo DBCombo1 
      Bindings        =   "frmECO.frx":0000
      DataField       =   "UserNumber"
      DataSource      =   "datECO"
      Height          =   315
      Left            =   6360
      TabIndex        =   2
      Top             =   150
      Width           =   1740
      _ExtentX        =   3069
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      ListField       =   "UserName"
      BoundColumn     =   "UserNumber"
      Text            =   ""
   End
   Begin VB.TextBox txtUserNumber 
      DataField       =   "UserNumber"
      DataSource      =   "datECO"
      Height          =   285
      Left            =   6600
      TabIndex        =   20
      Top             =   0
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Data datCurrentUser 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   4575
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "Users"
      Top             =   1560
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.TextBox txtUserName 
      DataField       =   "UserName"
      DataSource      =   "datCurrentUser"
      Enabled         =   0   'False
      Height          =   315
      Left            =   6375
      TabIndex        =   3
      Top             =   150
      Visible         =   0   'False
      Width           =   1665
   End
   Begin VB.TextBox txtAssemblies 
      DataField       =   "Assemblies"
      DataSource      =   "datECO"
      Height          =   315
      Left            =   3375
      TabIndex        =   5
      Top             =   525
      Width           =   4665
   End
   Begin VB.TextBox txtEffective 
      DataField       =   "Effective"
      DataSource      =   "datECO"
      Height          =   315
      Left            =   3375
      TabIndex        =   1
      Top             =   150
      Width           =   2190
   End
   Begin VB.TextBox txtDate 
      DataField       =   "Date"
      DataSource      =   "datECO"
      Height          =   315
      Left            =   975
      TabIndex        =   4
      Top             =   525
      Width           =   1365
   End
   Begin VB.Data datDoc 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   5730
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "Doc"
      Top             =   1560
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Data datECO 
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   5370
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "ECO"
      Top             =   3990
      Width           =   1245
   End
   Begin VB.TextBox txtDescription 
      DataField       =   "Description"
      DataSource      =   "datECO"
      Height          =   1140
      Left            =   975
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   6
      Top             =   900
      Width           =   7065
   End
   Begin VB.TextBox txtECONumber 
      DataField       =   "ECO"
      DataSource      =   "datECO"
      Enabled         =   0   'False
      Height          =   315
      Left            =   975
      TabIndex        =   0
      Top             =   150
      Width           =   1365
   End
   Begin TrueDBGrid60.TDBGrid dbgrdDocs 
      Bindings        =   "frmECO.frx":0014
      Height          =   1770
      Left            =   165
      OleObjectBlob   =   "frmECO.frx":0029
      TabIndex        =   7
      Top             =   2160
      Width           =   7920
   End
   Begin VB.Label Label6 
      Caption         =   "Creator:"
      Height          =   240
      Left            =   5775
      TabIndex        =   19
      Top             =   225
      Width           =   615
   End
   Begin VB.Label Label5 
      Caption         =   "Effective:"
      Height          =   240
      Left            =   2625
      TabIndex        =   18
      Top             =   225
      Width           =   690
   End
   Begin VB.Label Label4 
      Caption         =   "Fin Goods:"
      Height          =   240
      Left            =   2475
      TabIndex        =   17
      Top             =   600
      Width           =   840
   End
   Begin VB.Label Label3 
      Caption         =   "Date:"
      Height          =   240
      Left            =   450
      TabIndex        =   16
      Top             =   600
      Width           =   390
   End
   Begin VB.Label Label2 
      Caption         =   "Description:"
      Height          =   240
      Left            =   75
      TabIndex        =   15
      Top             =   975
      Width           =   840
   End
   Begin VB.Label Label1 
      Caption         =   "ECO #"
      Height          =   240
      Left            =   375
      TabIndex        =   14
      Top             =   225
      Width           =   540
   End
End
Attribute VB_Name = "frmECO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public OK As Boolean
Public ECONum As Integer
Dim SizeGridHeightAdj As Integer
Dim SizeGridWidthAdj As Integer
Dim SizeDataTopAdj As Integer
Dim SizeNavTopAdj As Integer
Dim SizeColWidthAdj As Integer
Dim ChangesColumn As Column
Dim x As Integer
Dim FormTitle As String
Public udtHoldForm As New HoldForm
Dim mblnComplete As Boolean
Dim mblnCreate As Boolean
Dim mblnEditAny As Boolean
Dim mblnEditOwn As Boolean
Dim mblnVoidAny As Boolean
Dim mblnVoidOwn As Boolean
Const mstrVoidCaption As String = "Mark Void"
Const mstrUnVoidCaption As String = "Un-Mark Void"
Const mstrCompleteCaption As String = "Mark Complete"
Const mstrUnCompleteCaption As String = "Un-Mark Complete"
Dim mvntOrigValue As Variant
Dim mblnSaveOK As Boolean

Private Sub cmdCancel_Click()
    Dim blnNotVoid, blnNotComplete, blnUserMatch, blnGoodDate As Boolean
    
    If ctrDataNav.EditMode Then 'Only do datanav cancel action if in editmode
        ctrDataNav.cmdDelete_Click  'Delete is cancel when in editmode
    End If
    'Update user and doctype lists
    UpdateUserAndDocType
    'Update buttons
    cmdEdit.Caption = "Edit"
    cmdVoid.Visible = True
    cmdCancel.Visible = False
    cmdJump.Enabled = True
    cmdCreate.Enabled = mblnCreate
    'Enable edit if not voided and not Completed and user has rights
    blnNotVoid = Not CBool(chkVoid.Value)   'CBool will make sure value is evaluated as boolean
    blnGoodDate = (Val(txtCompleteDate.Text) <> 0)    'Will be nozero if a real date
    blnNotComplete = Not (blnGoodDate And blnNotVoid)   'Date and not void means complete
    'blnUserMatch = UCase(Trim(DBCombo1.Text)) = UCase(Trim(usrUser.Name))
    blnUserMatch = (Val(txtUserNumber.Text) = usrUser.Number)
    cmdEdit.Enabled = (mblnEditAny Or (mblnEditOwn And blnUserMatch)) And blnNotComplete And blnNotVoid
    'Enable complete if not voided or complete or show unmark if not more than 1 week since complete
    If blnNotComplete Or Not blnNotVoid Then 'not complete or voided
        'Complete button enabled...
        cmdComplete.Enabled = mblnComplete And blnNotVoid  '...if user has rights and not voided
        cmdComplete.Caption = mstrCompleteCaption
    ElseIf Not blnNotComplete And blnGoodDate Then
        'Un-Complete button enabled
        cmdComplete.Enabled = mblnComplete And (DateDiff("d", _
            CDate(txtCompleteDate.Text), Date) < 8) '...if user has rights and within 8 days
        cmdComplete.Caption = mstrUnCompleteCaption
    Else    'No one can un-complete if above weren't true
        'Un-Complete button disabled
        cmdComplete.Enabled = False
        cmdComplete.Caption = mstrUnCompleteCaption
    End If
    'Enable void if not voided or complete or show unmark if not more than 30 days since void
    If blnNotVoid Or Not blnNotComplete Then    'voided or not complete
        'Void button enabled...
        cmdVoid.Enabled = (mblnVoidAny Or (mblnVoidOwn And blnUserMatch)) _
            And blnNotComplete  '... if [has rights or own] and not complete
        cmdVoid.Caption = mstrVoidCaption
    ElseIf Not blnNotVoid And blnGoodDate Then
        'Un-Void button enabled...
        cmdVoid.Enabled = mblnVoidAny And (DateDiff("d", _
            CDate(txtCompleteDate.Text), Date) < 31) '...if user has rights and within 30 days
        cmdVoid.Caption = mstrUnVoidCaption
    Else    'no one can un-void if above weren't true
        'Un-Void button disabled
        cmdVoid.Enabled = False
        cmdVoid.Caption = mstrUnVoidCaption
    End If
    'Disable Grid
    dbgrdDocs.AllowAddNew = False
    dbgrdDocs.AllowDelete = False
    dbgrdDocs.AllowUpdate = False
    If Not ctrDataNav.EditMode And EditAll Then
        cmdVoid.Enabled = True
        cmdEdit.Enabled = True
        cmdComplete.Enabled = True
    End If
End Sub

Private Sub cmdClose_Click()
    ctrDataNav.cmdClose_Click
End Sub

Private Sub cmdComplete_Click()
    VoidOrComplete cmdComplete
End Sub

Private Sub cmdCreate_Click()
    'Verify that the user wants to create an ECO.
    If Not UserAgrees("create a new ECO") Then
        Exit Sub
    End If
    ShowHourglass True
    'Create record in ECO database
    On Error GoTo AddECOError
    With ctrDataNav.DataControl.Recordset
        .AddNew
        'Set the creator name to the current user
        !UserNumber = usrUser.Number
        !Date = Date
        'Save the record
        .Update
        On Error GoTo 0
        'Goto the new ECO (which will refresh controls - see datECO_Reposition)
        .Bookmark = .LastModified
    End With
    'Edit it
    cmdEdit.Value = True
    ShowHourglass False
    Exit Sub
AddECOError:
    'Couldn't create new ECO - show error
    ShowHourglass False
    ShowError "creating ECO"
End Sub

Public Sub ErrorOnSave()
    mblnSaveOK = False
End Sub

Private Sub cmdEdit_Click()
    If ctrDataNav.EditMode Then
        mblnSaveOK = True
        ctrDataNav.cmdAdd_Click 'Add button is save button when in edit mode.
        If Not mblnSaveOK Then
            Exit Sub
        End If
        cmdCancel.Value = True 'Click cancel button now that edit mode is done.
    Else
        ctrDataNav.cmdEdit_Click
        cmdEdit.Caption = "Save"
        cmdVoid.Visible = False
        cmdCancel.Visible = True
        cmdJump.Enabled = False
        cmdComplete.Enabled = False
        cmdCreate.Enabled = False
        cmdVoid.Enabled = False
        'Enable Grid
        dbgrdDocs.AllowAddNew = True
        dbgrdDocs.AllowDelete = True
        dbgrdDocs.AllowUpdate = True
        'Update user and doctype lists
        UpdateUserAndDocType
        'Enable user list for ECO masters
        DBCombo1.Enabled = UserECOMaster
    End If
End Sub

Private Sub cmdJump_Click()
    ctrDataNav.cmdFind_Click
End Sub

Private Sub cmdVoid_Click()
    VoidOrComplete cmdVoid
End Sub

Private Sub datECO_Error(DataErr As Integer, Response As Integer)
    'Handle main ECO table errors using ctrDataNav
    ctrDataNav.DataError DataErr, Response
End Sub

Private Sub datECO_Reposition()
    Static Init
    If Init < 2 Then
        Init = Init + 1
        Exit Sub
    End If
    ctrDataNav.DataReposition
    'SizeColumns
End Sub

Public Sub DataNavAfterRepos()
    Dim qdfTemp As QueryDef
    Dim rstTemp As Recordset
    Dim strCaption As String
    Dim strCompleteDate As String
    
    'See if voided or Completed
    If IsDate(txtCompleteDate) Then
        strCompleteDate = CDate(txtCompleteDate)
    Else
        strCompleteDate = "on unknown date"
    End If
    If CBool(chkVoid) Then  'Voided
        strCaption = " marked void " & strCompleteDate
    ElseIf Val(txtCompleteDate) <> 0 Then   'Completed
        strCaption = " marked complete " & strCompleteDate
    End If
    If strCaption <> "" Then
        'Get CompleteUser name
        Set qdfTemp = dbEng.QueryDefs("Current User")
        qdfTemp("User Number") = txtCompleteUser.Text
        Set rstTemp = qdfTemp.OpenRecordset(dbOpenSnapshot)
        If Not rstTemp.EOF Then
            strCaption = strCaption & " by " & rstTemp!UserName
        End If
    End If
    'Update caption
    Me.Caption = FormTitle & " #" & txtECONumber & strCaption
    'Setup default ECO Number for document list
    dbgrdDocs.Columns("ECO").DefaultValue = txtECONumber
    'Handle edit and void buttons
    cmdCancel.Value = True 'This will set the buttons right
End Sub

Private Sub datECO_Validate(Action As Integer, Save As Integer)
    'Make sure action is acceptable to DataNav control
    ctrDataNav.CheckDataAction Action, Save
End Sub

Private Sub dbgrdDocs_AfterColEdit(ByVal ColIndex As Integer)
    Dim blnPartOrDocType As Boolean
    Dim strNewDesc As String
    Dim strPartNumber, strDocSType As String
    Dim intDocType As Integer
    Dim qdfTemp As QueryDef
    Dim rstTemp As Recordset
    Dim vntTemp As Variant
    Dim strMessage As String
    
    vntTemp = dbgrdDocs.Columns("Part#").Value
    strPartNumber = IIf(IsNull(vntTemp), "", vntTemp)
    strDocSType = GetDocSType(strPartNumber)
    strPartNumber = StripDocSType(strPartNumber)
    vntTemp = dbgrdDocs.Columns("Doc Type").Value
    intDocType = IIf(IsNull(vntTemp), 0, vntTemp)
    Select Case dbgrdDocs.Columns(ColIndex).Caption
    Case "Part#"
        blnPartOrDocType = True
        If strDocSType <> "" Then
            'Autoselect the document type.
            Set rstTemp = dbEng.OpenRecordset("Select Doc From DocType Where ShortType = '" & strDocSType & "'", dbOpenSnapshot)
            If rstTemp.EOF Then
                dbgrdDocs.Columns("Doc Type").Value = 0
            Else
                intDocType = Val(rstTemp!Doc)
                dbgrdDocs.Columns("Doc Type").Value = intDocType
            End If
            'Set part number to be without document type.
            dbgrdDocs.Columns("Part#").Value = strPartNumber
        End If
        'If a DocType is selected then Lookup Old Rev and DocSize
    Case "Doc Type"
        blnPartOrDocType = True
    End Select
    
    If blnPartOrDocType Then
        'Get proper description if part or doc type changed - try doc prefix first
        If strDocSType = "" Then
            'Attempt to get short doc type
            Set rstTemp = dbEng.OpenRecordset("Select * From DocType Where Doc = " & Val(dbgrdDocs.Columns("Doc Type").Value), dbOpenSnapshot)
            If Not rstTemp.EOF Then
                strDocSType = IIf(IsNull(rstTemp!ShortType), "", rstTemp!ShortType)
            End If
        End If
        strNewDesc = Trim(GetPartDesc(strDocSType & strPartNumber, True))
        'Check description and get default if needed.
        If strNewDesc = "" Or strNewDesc = cNotInMacola Then
            strNewDesc = Trim(GetPartDesc(strPartNumber, True))
        End If
        With dbgrdDocs.Columns("Part Description")
            If .Value <> "" Then
                If Trim(.Value) <> Trim(strNewDesc) Then
                    'If desc wasn't empty, prompt user to change
                    If MsgBox("Change part description from" & vbCrLf _
                        & "'" & .Value & "'" & vbCrLf _
                        & "to '" & strNewDesc & "'", _
                        vbQuestion + vbYesNo) = vbYes Then
                        .Value = strNewDesc
                    End If
                End If
            Else
                'If Desc on grid is empty replace description
                .Value = strNewDesc
            End If
        End With
    End If
    'If part or doc type change then see if another ECO is outstanding
        'for that part and doc type.  Also if Part # is not empty then
        'lookup Old Rev
    'Don't do anything if doctype or part are empty
    If blnPartOrDocType And Not (intDocType = 0 Or strPartNumber = "") Then
        'BE CAREFUL IF USER IS IN ADD NEW MODE ON GRID
            '- ACTS WIERD IF GETS MESSAGE BOX
        'See if user already modifying current doc on current ECO
        Set rstTemp = datDoc.Recordset.Clone
        With rstTemp
            Do While Not .EOF
                'If same part and doc but not DocID then show error
                If strPartNumber = !Part And _
                    intDocType = !Doc And _
                    Val(dbgrdDocs.Columns("UniqueDocID").Value) _
                    <> !UniqueDocID Then
                    MsgBox "Sorry, this document is already being modified on this ECO", vbExclamation
                    dbgrdDocs.Columns(ColIndex).Value = 0
                    intDocType = 0
                    dbgrdDocs.SelStartCol = ColIndex
                End If
                .MoveNext
            Loop
        End With
        If intDocType = 0 Then
            dbgrdDocs.SetFocus
            Exit Sub
        End If
        'Open revisions and ECO's
        Set qdfTemp = dbEng.QueryDefs("Doc is being ECOd")
        qdfTemp("Part Number") = strPartNumber
        qdfTemp("Doc Number") = intDocType
        qdfTemp("Current ECO") = Val(txtECONumber.Text)
        Set rstTemp = qdfTemp.OpenRecordset(dbOpenSnapshot)
        'Go through to see if anyone is making change to same doc
        strMessage = ""
        With rstTemp
        Do While Not .EOF
            strMessage = strMessage & "To revision " & rstTemp!Rev _
                & " by " & Trim(rstTemp!UserName) _
                & " on ECO " & rstTemp!ECO _
                & " dated " & rstTemp!Date & vbCrLf
            .MoveNext
        Loop
        End With
        For Each vntTemp In dbgrdDocs.Columns("Doc Type").ValueItems
            If vntTemp.Value = intDocType Then
                Exit For
            End If
        Next
        If strMessage <> "" Then
            strMessage = "Warning, the " & strPartNumber & " " _
                & vntTemp.DisplayValue & vbCrLf _
                & "is already being modified:" & vbCrLf _
                & vbCrLf & strMessage
            MsgBox strMessage, vbExclamation, "Warning"
        Else
            'Get latest rev
            Set qdfTemp = dbEng.QueryDefs("Last Revision Less This ECO")
            qdfTemp("ECO Number") = Val(txtECONumber.Text)
            qdfTemp("Part Number") = strPartNumber
            qdfTemp("Doc Number") = intDocType
            Set rstTemp = qdfTemp.OpenRecordset(dbOpenSnapshot)
            If rstTemp.EOF Then
                strNewDesc = "-"
            Else
                strNewDesc = rstTemp!Rev
            End If
            With dbgrdDocs.Columns("Old")
                If .Value <> "" Then
                    If Trim(.Value) <> Trim(strNewDesc) Then
                        'If desc wasn't empty, prompt user to change
                        If MsgBox("Change old revision from" & vbCrLf _
                            & "'" & .Value & "'" & vbCrLf _
                            & "to '" & strNewDesc & "'", _
                            vbQuestion + vbYesNo) = vbYes Then
                            .Value = strNewDesc
                        End If
                    End If
                Else
                    'If Desc on grid is empty replace description
                    .Value = strNewDesc
                End If
            End With
        End If
    End If
    dbgrdDocs.SetFocus
End Sub

Private Sub dbgrdDocs_BeforeColEdit(ByVal ColIndex As Integer, ByVal KeyAscii As Integer, Cancel As Integer)
    If dbgrdDocs.Columns(ColIndex).Caption = "Doc Type" And KeyAscii <> 0 Then
        'Show the drop down box.
        SendKeys "%{DOWN}"
    End If
    mvntOrigValue = dbgrdDocs.Columns(ColIndex).Value
End Sub

Private Sub dbgrdDocs_BeforeDelete(Cancel As Integer)
    If MsgBox("Are you sure you want to delete the selected row?", vbYesNo + vbQuestion) = vbNo Then
        Cancel = 1
    End If
    'Set focus back to grid when done prompting user so user can press delete again if nescessary
    dbgrdDocs.SetFocus
End Sub

Private Sub dbgrdDocs_BeforeUpdate(Cancel As Integer)
    If dbgrdDocs.AddNewMode = dbgAddNewPending Then
        'New record being added - validate
        dbgrdDocs.Columns("ECO").Value = txtECONumber
        'Revision cannot be blank
        'Part Number cannot be blank
        'DocType cannot be zero
        'DocSize?
    End If
    'User has now made a change in the grid - mark data nav to prompt to save
    ctrDataNav.DataChanged = True
End Sub

Private Sub dbgrdDocs_Error(ByVal DataError As Integer, Response As Integer)
    'Handle errors
    If DataError = 16389 Then   'Action was cancelled by code
        Response = 0
    End If
End Sub

Private Sub dbgrdDocs_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        SendKeys "{Down}{Home}" 'Move to next record
    End If
End Sub

Private Sub dbgrdDocs_LostFocus()
    If dbgrdDocs.AllowUpdate Then
        'Force current row to update
        On Error GoTo UpdateErr
        dbgrdDocs.Update
        On Error GoTo 0
    End If
    Exit Sub
UpdateErr:
    MsgBox Err.Number & " " & Err.Description, vbExclamation
End Sub

Private Sub dbgrdDocs_SelChange(Cancel As Integer)
    'Make sure the selected row can be deleted by pressing del key.
    dbgrdDocs.SetFocus
End Sub

Public Sub PrintItem(blnPreview As Boolean)
    Dim strReportCaption As String
    strReportCaption = "ECO " & txtECONumber
    PrintReport "ECO.rpt", strReportCaption, blnPreview, True, CLng(txtECONumber)
End Sub

Private Sub Form_Load()
    Dim wspDataSpace As Workspace
    Dim dbTemp As Database
    Dim qdfDocuments As QueryDef
    Dim qdfUserName As QueryDef

    'See what rights the user has and set buttons
    mblnComplete = UserECOMaster
    mblnCreate = UserECOMaster Or UserECOCreator
    mblnEditAny = UserECOMaster
    mblnEditOwn = UserECOCreator
    mblnVoidAny = UserECOMaster
    mblnVoidOwn = UserECOCreator
    cmdCancel.Value = True
    
    'Setup workspace for transactional updating of tables
    Set wspDataSpace = CreateWorkspace("", "admin", "")
    Set dbTemp = wspDataSpace.OpenDatabase(usrUser.MainDir & "\Eng.mdb")
    'Set dbTemp = dbEng
    ctrDataNav.Transactional = True
    Set ctrDataNav.DataSpace = wspDataSpace
    
    FormTitle = Me.Caption
    'Setup Document List Query
    Set qdfDocuments = dbTemp.QueryDefs("Document List for Grid")
    qdfDocuments("ECO Number") = ""
    
    'Setup User Name Query
    Set qdfUserName = dbTemp.QueryDefs("Current User")
    
    With ctrDataNav
        'Setup DataNav control
        Set .LinkControl = txtECONumber
        .SingleFind = True
        Set .LinkControl2 = txtUserNumber
        Set .DataControl = datECO
        Set .DataControl.Recordset = dbTemp.OpenRecordset("Select * From ECO Order by ECO", , dbDenyWrite)
        .SearchField = "ECO"
        .AddBoundControls .BoundControls, txtEffective, txtDate, txtDescription, txtAssemblies, DBCombo1
        'Add child data controls to DataNavChildren collection
        .DataChildren.Add datDoc, qdfDocuments, "ECO Number", "", "", dbOpenDynaset
        .DataChildren.Add datCurrentUser, qdfUserName, "User Number", "", "", iLinkNumber:=2
        .Setup
    End With
    'Locate ECO Number if given
    If ECONum > 0 Then
        datECO.Recordset.FindFirst "ECO = " & ECONum
        If datECO.Recordset.NoMatch Then
            'Display message and exit if not found
            MsgBox "ECO " & ECONum & " not found.", vbExclamation
            Exit Sub
        End If
    Else
        'Move to the last record
        datECO.Recordset.MoveLast
    End If
    SizeGridHeightAdj = 5355 - dbgrdDocs.Height
    SizeGridWidthAdj = 8325 - dbgrdDocs.Width
    SizeDataTopAdj = datECO.Top - (dbgrdDocs.Top + dbgrdDocs.Height)
    SizeNavTopAdj = ctrDataNav.Top - datECO.Top
    dbgrdDocs.Columns("Desc of Change").Width = dbgrdDocs.Width - SizeColWidthAdj
    dbgrdDocs.Columns("UniqueDocID").Locked = True
    dbgrdDocs.Columns("ECO").Locked = True
    
    UpdateUserAndDocType True
    SizeColumns
    ctrDataNav.CheckDataChanged = True
    
    OK = True
    Exit Sub
End Sub

Private Sub Form_Resize()
    Dim lGridHeight As Long
    Dim lGridWidth As Long
    Dim lNavigationTop As Long

    'Figure out what grid size should bet
    lGridHeight = ZeroOrAbove(Me.Height - SizeGridHeightAdj)
    lGridWidth = ZeroOrAbove(Me.Width - SizeGridWidthAdj)
    
    'Resize Grid
    dbgrdDocs.Height = lGridHeight
    dbgrdDocs.Width = lGridWidth
    dbgrdDocs.Columns("Desc of Change").Width = ZeroOrAbove(dbgrdDocs.Width - SizeColWidthAdj)
    
    'Move DataNav Buttons
    datECO.Top = dbgrdDocs.Top + dbgrdDocs.Height + SizeDataTopAdj
    lNavigationTop = datECO.Top + SizeNavTopAdj
    ctrDataNav.Top = lNavigationTop
    cmdCreate.Top = lNavigationTop
    cmdEdit.Top = lNavigationTop
    cmdVoid.Top = lNavigationTop
    cmdCancel.Top = lNavigationTop
    cmdComplete.Top = lNavigationTop
    cmdJump.Top = lNavigationTop
    cmdClose.Top = lNavigationTop
    txtDescription.Width = ZeroOrAbove(Me.Width - 1200)
End Sub

Private Sub SizeColumns()
    Dim col As TrueDBGrid60.Column
    
    x = 0
    For Each col In dbgrdDocs.Columns
        If Not col.Caption = "Desc Of Change" And _
            Not col.Caption = "OriginalFileName" And _
            Not col.Caption = "UniqueDocID" And _
            col.Visible Then
            x = x + col.Width
        End If
    Next
    SizeColWidthAdj = x + 325 + 300 '325 is the diff between grid width and col widths
                                    '2nd number is width of scroll bar if visible
    dbgrdDocs.Columns("Desc Of Change").Width = dbgrdDocs.Width - SizeColWidthAdj
End Sub

Private Function DocChangeOK()
    'See if doc has already been ECO'd on a subsequent ECO
    'See if doc is being ECO'd on a previous ECO
End Function

Private Sub ShowError(strAction As String)
    MsgBox "Error " & strAction & " - Error #" & Err.Number & " " & Err.Description, vbExclamation
End Sub

Private Function UserAgrees(strAction As String) As Boolean
    If MsgBox("Are you sure you want to " & strAction & "?", _
        vbQuestion + vbDefaultButton2 + vbYesNo, _
        StrConv(strAction, vbProperCase)) = vbYes Then
        UserAgrees = True
    End If
End Function

Private Function ButtonIsUn(cmdTemp As CommandButton) As Boolean
    If UCase(Left(cmdTemp.Caption, 1)) = "U" Then
        ButtonIsUn = True
    End If
End Function

Private Sub VoidOrComplete(cmdTemp As CommandButton)
    Dim strAskUser As String
    Dim strErrorPrompt As String
    Dim dtmDate As Date
    Dim blnVoid As Boolean
    
    'Decide which prompts to show
    If cmdTemp.Name = "cmdComplete" Then
        'Complete button was pressed
        strAskUser = "mark current ECO complete"
        strErrorPrompt = "marking current ECO complete"
    Else
        'Void button was pressed
        strAskUser = "void current ECO"
        strErrorPrompt = "voiding current ECO"
        blnVoid = True
    End If
    
    'See if in Un mode (unvoid or unmark complete)
    If ButtonIsUn(cmdTemp) Then
        If blnVoid = True Then
            'Void button was pressed but is in un-void mode
            blnVoid = False
        End If
        dtmDate = 0
        strAskUser = "un-" & strAskUser
        strErrorPrompt = "un-" & strErrorPrompt
    Else
        dtmDate = Now
    End If
    
    'Double check that the user really wants to do this.
    If Not UserAgrees(strAskUser) Then
        Exit Sub
    End If
    
    ShowHourglass True
    'Mark the ECO appropriately
    With ctrDataNav.DataControl.Recordset
        On Error GoTo VoidOrCompleteError
        .Edit
        !CompleteUser = usrUser.Number
        !CompleteDate = IIf(dtmDate = 0, Null, dtmDate)
        !Void = blnVoid
        .Update 'This updates the record and executes the reposition code
            'which resets the buttons
        On Error GoTo 0
    End With
    ShowHourglass False
    Exit Sub

VoidOrCompleteError:
    'Couldn't VoidOrComplete - show error
    ShowError strErrorPrompt
    ShowHourglass False
End Sub

Private Sub UpdateUserAndDocType(Optional blnForceUpdate As Boolean)
    Dim Item As New ValueItem
    Dim qdfTemp As QueryDef
    Dim rstTemp As Recordset
    Dim strPlusInactive As String
    Static blnLastWasEdit As Boolean
    
    'Don't update lists if not needed
    If ((blnLastWasEdit And ctrDataNav.EditMode) Or _
        (Not blnLastWasEdit And Not ctrDataNav.EditMode)) And _
        Not blnForceUpdate Then
        Exit Sub
    End If
    
    'Handle as needed for edit mode or regular mode
    blnLastWasEdit = ctrDataNav.EditMode
    If Not ctrDataNav.EditMode Then
        strPlusInactive = " plus Inactive"
    End If
    
    'Deal with document type list
    With dbgrdDocs.Columns("Doc Type").ValueItems
        'Delete old document type list
        .Clear
        'Get new document type list
        Set qdfTemp = dbEng.QueryDefs("Document Types" & strPlusInactive)
        Set rstTemp = qdfTemp.OpenRecordset(dbOpenSnapshot)
        'Fill drop down box with new list
        Do While Not rstTemp.EOF
            Item.Value = rstTemp!Doc
            Item.DisplayValue = rstTemp!Type
            .Add Item
            rstTemp.MoveNext
        Loop
    End With
    dbgrdDocs.Columns("Doc Type").DefaultValue = "Bill of Materials"
    
    'Deal with user name list
    Set qdfTemp = dbEng.QueryDefs("Active ECO Users" & strPlusInactive)
    Set Data1.Recordset = qdfTemp.OpenRecordset(dbOpenSnapshot)
End Sub

